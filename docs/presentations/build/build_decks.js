// The four decks of docs/presentations/ (user 2026-11-24: "consolidate the PPTs and reduce by 1-2 ... an introduction
// to CPAT_AI, a user guide to using CPAT_AI for country work, a user guide to developing CPAT_AI; and finally
// CPAT_Python all-in-one presentation ... don't be too lossy ... make sure everything is up to date. Include new
// features."). One builder, one theme, four decks (the six decks 00-05 of 2026-11-17 to 2026-11-21 merged into them):
//   01_CPAT-AI_Introduction_latest.pptx   for everyone: what CPAT-AI is and why, what it covers, where it stands,
//                                         what is new in 2.2, the documentation, next steps (old 02 pitch, old 04)
//   02_CPAT-AI_CountryWork_latest.pptx    the user guide for country work: get it, activate, tailor, slice,
//                                         scenarios, settings, the dashboards, the MT (old 00, old 02 guide, old 01)
//   03_CPAT-AI_Developing_latest.pptx     the user guide for developing CPAT-AI: the repository, AI assistants,
//                                         rules, checks, how we work on GitHub, releasing (old 01, old 05 parts 2-3,
//                                         the team deck "How we work on GitHub" of 2026-11-23)
//   04_CPAT-AI_Python_latest.pptx         CPAT-AI Python (Coded CPAT) all in one, with its design questions
//                                         (old 03, old 05 part 1)
// Facts as of 14 December 2026 (2.2.x; the 2.2.5 release): CPAT and the MT 2.2.5 in excel_ai/1. Latest Cpat
// (MT_v2.2.5.xlsm, CPAT_v2.2.5_prebuild.xlsx with the data file CPAT_data.xlsx; the MT writes CPAT_v2.2.5_<n>s.xlsb);
// the module versions are on CPAT's tab Control and in excel_ai/core/CHANGELOG.md (not repeated here, so the decks do not
// go stale at every release); the User-defined page as excel_ai/mitigation/policy_ui/ui_spec.py (sections A-F of 2.2.x);
// the MT's tabs Overview (was Dashboard, 2.2.1) and Macros. Sources: excel_ai/core/CHANGELOG.md, coded/CHANGELOG.md,
// RELEASING.md, CONTRIBUTING.md, CONTRIBUTING_SHORT.md, .github/CODEOWNERS, excel_ai/core/NORMS.md 3l,
// data/editions.csv, coded/DESIGN_QUESTIONS.md, excel_ai/core/BUGS.md and ISSUES.md.
// Screenshots in img/: renders of the public-data release CPAT_v1.9.58 (2.0 layout; captions say "illustrative");
// the Copilot screens are from GitHub's "GitHub Copilot app for Beginners" (MIT License).
//
//   NODE_PATH=<node_modules with pptxgenjs, react, react-dom, react-icons, sharp> \
//   PPTX_SKILL=<pptx skill dir> node docs/presentations/build/build_decks.js [1 2 3 4]
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const HERE = __dirname;
const IMG = (f) => path.join(HERE, "img", f);
const OUTDIR = path.join(HERE, "..");
const DATE = "14 December 2026";
const THEME = {
  name: "CPAT-AI",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E2622", lt1: "FFFFFF", dk2: "0D3B2B", lt2: "EEF6EF",
    accent1: "00AE49", accent2: "92D050", accent3: "FFF59D", accent4: "2E75B6",
    accent5: "ED7D31", accent6: "6B7570", hlink: "00843A", folHlink: "5E7A6A",
  },
};
const H = THEME.colors;
const W = 13.333, M = 0.6, CW = W - 2 * M;
const ILL = "illustrative (2.0 layout)";
const F30 = "FROM 30 NOVEMBER 2026 · ";

// ---------- icons (rendered once) ----------
const ICONS = new Map();
async function icon(Comp, color) {
  if (!Comp) throw new Error("unknown icon");
  const key = Comp.name + color;
  if (!ICONS.has(key)) {
    const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: 256 }));
    const buf = await sharp(Buffer.from(svg)).png().toBuffer();
    ICONS.set(key, "image/png;base64," + buf.toString("base64"));
  }
  return ICONS.get(key);
}

// ---------- the deck frame: theme, two layouts, sections ----------
function newDeck(title, foot) {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = title;
  pres.author = "WB CPAT Team";
  pres.company = "World Bank";
  const C = pres.SchemeColor;
  pres.defineSlideMaster({
    title: "DARK",
    background: { color: H.dk2 },
    objects: [
      { placeholder: { options: { name: "kicker", type: "body", x: M, y: 0.7, w: 9, h: 0.4, fontSize: 14, bold: true,
        color: C.accent2, charSpacing: 2, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: M, y: 1.2, w: 6.9, h: 2.3, fontSize: 38, bold: true,
        color: C.background1, align: "left", valign: "top", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: M, y: 3.7, w: 6.7, h: 2.9, fontSize: 17,
        color: C.background2, valign: "top", margin: 0 }, text: "" } },
      { text: { text: foot, options: { x: M, y: 6.95, w: 9, h: 0.3, fontSize: 10, color: C.accent2, margin: 0 } } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: H.lt1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { placeholder: { options: { name: "kicker", type: "body", x: M, y: 0.35, w: 10, h: 0.3, fontSize: 12, bold: true,
        color: C.accent1, charSpacing: 2, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: M, y: 0.65, w: CW, h: 0.75, fontSize: 28,
        bold: true, color: C.text2, align: "left", valign: "top", margin: 0 }, text: "" } },
      { text: { text: foot, options: { x: M, y: 7.05, w: 10, h: 0.3, fontSize: 10, color: C.accent6, margin: 0 } } },
    ],
    slideNumber: { x: W - M - 0.5, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: H.accent6, align: "right" },
  });
  const X = { pres, C, cur: null };
  X.section = (t) => { pres.addSection({ title: t }); X.cur = t; };
  X.slide = (kicker, title) => {
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: X.cur });
    s.addText(kicker, { placeholder: "kicker" });
    s.addText(title, { placeholder: "title" });
    return s;
  };
  X.dark = (kicker, title, body) => {
    const s = pres.addSlide({ masterName: "DARK", sectionTitle: X.cur });
    s.addText(kicker, { placeholder: "kicker" });
    s.addText(title, { placeholder: "title" });
    if (Array.isArray(body)) {
      s.addText(body.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < body.length - 1 } })),
        { placeholder: "body", paraSpaceAfter: 8 });
    } else if (body) s.addText(body, { placeholder: "body" });
    return s;
  };
  X.write = async (name) => {
    const out = path.join(OUTDIR, name);
    await pres.writeFile({ fileName: out });
    await applyTheme(out, THEME);
    return out;
  };
  return X;
}

// ---------- helpers ----------
const B = (t) => ({ text: t, options: { bold: true } });
const T = (t) => ({ text: t });
const CODE = (t) => ({ text: t, options: { fontFace: "Courier New", fontSize: 12.5, color: H.dk2 } });
function bullets(items, o = {}) {
  return items.map((t, i) => {
    const runs = Array.isArray(t) ? t : [{ text: t }];
    return runs.map((r, j) => ({ text: r.text, options: { ...(r.options || {}),
      bullet: j === 0 ? (o.bullet === false ? false : { indent: 14 }) : undefined,
      breakLine: j === runs.length - 1 && i < items.length - 1, paraSpaceAfter: o.space || 6 } }));
  }).flat();
}
function card(X, s, x, y, w, h, fill, name) {
  s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08,
    fill: { color: fill || H.lt2 }, line: { color: fill || H.lt2 }, objectName: name || "card" });
}
function txt(s, t, x, y, w, h, o = {}) {
  s.addText(t, { x, y, w, h, fontSize: o.fs || 14, color: o.color || H.dk1, bold: o.bold, italic: o.italic,
    valign: o.valign || "top", align: o.align, margin: 0, isTextBox: true, paraSpaceAfter: o.space || 4,
    fontFace: o.mono ? "Courier New" : undefined });
}
// a numbered circle, a bold head and a text under it
function step(X, s, x, y, w, n, head, body, o = {}) {
  const d = 0.5;
  s.addShape(X.pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: o.fill || H.accent1 }, line: { color: o.fill || H.accent1 } });
  s.addText(String(n), { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: 16, bold: true,
    color: "FFFFFF", margin: 0, isTextBox: true });
  s.addText([{ text: head, options: { bold: true, fontSize: o.hs || 16, color: H.dk2, breakLine: true } },
    ...(Array.isArray(body) ? body : [{ text: body }]).map((r) => ({ text: r.text,
      options: { fontSize: o.fs || 13.5, color: H.dk1, ...(r.options || {}) } }))],
  { x: x + d + 0.2, y: y - 0.04, w: w - d - 0.2, h: o.h || 0.9, valign: "top", margin: 0, isTextBox: true });
}
async function circ(X, s, Comp, x, y, d = 0.6, fill) {
  s.addShape(X.pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill || H.accent1 }, line: { color: fill || H.accent1 } });
  s.addImage({ data: await icon(Comp, "FFFFFF"), x: x + d * 0.22, y: y + d * 0.22, w: d * 0.56, h: d * 0.56 });
}
async function iconHead(X, s, Comp, x, y, head, o = {}) {
  const d = o.d || 0.6;
  await circ(X, s, Comp, x, y, d, o.fill);
  s.addText(head, { x: x + d + 0.15, y, w: o.w || 3, h: d, fontSize: o.hs || 17, bold: true, color: H.dk2,
    valign: "middle", margin: 0, isTextBox: true });
}
function table(X, s, rows, x, y, w, colW, o = {}) {
  const fs = o.fs || 13;
  s.addTable(rows.map((r, i) => r.map((c, j) => ({ text: c, options: {
    bold: i === 0 || (o.boldFirst && j === 0), color: i === 0 ? "FFFFFF" : (o.colColor && o.colColor[j]) || H.dk1,
    fill: { color: i === 0 ? H.dk2 : (i % 2 ? "FFFFFF" : H.lt2) }, fontSize: fs, valign: "middle",
    fontFace: o.mono && o.mono[j] && i > 0 ? "Courier New" : undefined } }))),
  { x, y, w, colW, border: { type: "solid", pt: 0.5, color: "C9D3CC" }, margin: [3, 6, 3, 6],
    rowH: o.rowH || 0.4, autoPage: false });
}
function note(X, s, t, y = 6.35, h = 0.55) {
  card(X, s, M, y, CW, h, "FFF9C4", "note");
  txt(s, t, M + 0.2, y + 0.06, CW - 0.4, h - 0.12, { fs: 13, valign: "middle" });
}
function shot(s, file, x, y, w, pw, ph, alt, caption) {
  const h = w * ph / pw;
  s.addImage({ path: IMG(file), x, y, w, h, altText: alt, line: { color: H.accent6, width: 0.75 } });
  if (caption) txt(s, caption, x, y + h + 0.08, w, 0.3, { fs: 11, italic: true, color: H.accent6 });
  return h;
}
// a slide of 2-4 cards (icon, title, text) and an optional line under them
async function cardsSlide(X, kicker, title, items, foot, o = {}) {
  const s = X.slide(kicker, title);
  const n = items.length, gap = 0.25, w = (CW - gap * (n - 1)) / n, h = o.h || 3.6;
  for (let i = 0; i < n; i++) {
    const [t, d, Comp, col] = items[i];
    const x = M + i * (w + gap);
    card(X, s, x, 1.65, w, h, H.lt2, t);
    await circ(X, s, Comp, x + 0.3, 1.9, 0.75, col);
    txt(s, t, x + 0.3, 2.85, w - 0.6, 0.75, { fs: o.ts || 19, bold: true, color: H.dk2 });
    s.addText(Array.isArray(d) ? bullets(d, { space: 6 }) : d, { x: x + 0.3, y: 3.6, w: w - 0.6, h: h - 2.05,
      fontSize: o.fs || 14, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }
  if (foot) txt(s, foot, M, 1.65 + h + 0.3, CW, 0.7, { fs: 15 });
  return s;
}
// a picture on the left, bullets on the right (or the picture across the top and bullets below)
function picSlide(X, kicker, title, file, pw, ph, alt, caption, items, wide, o = {}) {
  const s = X.slide(kicker, title);
  if (wide) {
    const h = shot(s, file, M, 1.6, CW, pw, ph, alt, caption);
    s.addText(bullets(items, { space: 6 }), { x: M, y: 1.6 + h + 0.5, w: CW, h: 6.85 - (1.6 + h + 0.5),
      fontSize: o.fs || 14, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  } else {
    let w = o.w || 7.2; if (w * ph / pw > 4.9) w = 4.9 * pw / ph;
    shot(s, file, M, 1.6, w, pw, ph, alt, caption);
    s.addText(bullets(items, { space: o.space || 8 }), { x: M + w + 0.4, y: 1.6, w: CW - w - 0.4, h: 5.2,
      fontSize: o.fs || 14, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }
  return s;
}
// big numbers
function statsSlide(X, kicker, title, stats, foot) {
  const s = X.slide(kicker, title);
  const n = stats.length, cols = n > 4 ? 3 : n, gap = 0.25, w = (CW - gap * (cols - 1)) / cols;
  const rowsN = Math.ceil(n / cols), h = rowsN > 1 ? 2.1 : 3.0;
  stats.forEach(([v, l], i) => {
    const x = M + (i % cols) * (w + gap), y = 1.65 + Math.floor(i / cols) * (h + 0.2);
    card(X, s, x, y, w, h, H.lt2, "stat " + v);
    txt(s, v, x + 0.3, y + 0.15, w - 0.6, 0.95, { fs: 40, bold: true, color: H.accent1 });
    txt(s, l, x + 0.3, y + 1.1, w - 0.6, h - 1.2, { fs: 14 });
  });
  if (foot) txt(s, foot, M, 6.4, CW, 0.5, { fs: 13, italic: true, color: H.accent6 });
  return s;
}
function tableSlide(X, kicker, title, rows, colW, foot, o = {}) {
  const s = X.slide(kicker, title);
  table(X, s, rows, M, 1.6, CW, colW, { fs: o.fs || 14, rowH: o.rowH || 0.5, boldFirst: true, mono: o.mono });
  if (foot) txt(s, foot, M, o.footY || 6.45, CW, 0.45, { fs: 13, italic: true, color: H.accent6 });
  return s;
}
// numbered list on the right of a dark slide
function darkList(X, s, items, o = {}) {
  items.forEach((t, i) => {
    const y = (o.y || 1.2) + i * (o.dy || 1.0);
    s.addShape(X.pres.shapes.OVAL, { x: 8.0, y, w: 0.55, h: 0.55, fill: { color: H.accent1 }, line: { color: H.accent1 } });
    s.addText(String(i + 1), { x: 8.0, y, w: 0.55, h: 0.55, align: "center", valign: "middle", fontSize: 16, bold: true,
      color: "FFFFFF", margin: 0, isTextBox: true });
    txt(s, t, 8.75, y - 0.12, 4.2, 0.8, { fs: o.fs || 15, color: "FFFFFF", valign: "middle" });
  });
}
// the last-but-one slide of every deck: the four decks
const DECKS = [
  ["01", "Introduction to CPAT-AI", "01_CPAT-AI_Introduction_latest.pptx",
    "What it is and why, what it covers, where it stands, what is new in 2.2, the documentation", "Everyone", H.accent1],
  ["02", "User guide: CPAT-AI for country work", "02_CPAT-AI_CountryWork_latest.pptx",
    "Get it, activate, tailor and slice for your country, scenarios and settings, the dashboards, the MT and its macros", "Country teams", H.accent5],
  ["03", "User guide: developing CPAT-AI", "03_CPAT-AI_Developing_latest.pptx",
    "The repository, Claude and Copilot, rules and checks, how we work on GitHub, releases", "Developers, people and AI agents", H.accent4],
  ["04", "CPAT-AI Python (Coded CPAT)", "04_CPAT-AI_Python_latest.pptx",
    "The same model in Python: how it works, testing, the app and the package, the design questions", "Analysts who code", H.dk2],
];
function otherDecks(X, n) {
  const s = X.slide("THE OTHER DECKS", "Four decks in docs/presentations, one for each audience");
  DECKS.forEach(([k, t, f, d, who, col], i) => {
    const y = 1.6 + i * 1.18, me = Number(k) === n;
    card(X, s, M + 1.05, y - 0.05, CW - 1.05, 1.02, me ? "FFF9C4" : H.lt2, "deck " + k);
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x: M, y: y - 0.05, w: 0.85, h: 1.02, rectRadius: 0.06, fill: { color: col }, line: { color: col } });
    txt(s, k, M, y - 0.05, 0.85, 1.02, { fs: 22, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, [{ text: t + (me ? "  (this deck)" : ""), options: { bold: true, fontSize: 16, color: H.dk2, breakLine: true } },
      { text: f, options: { fontSize: 12, fontFace: "Courier New", color: H.accent6, breakLine: true } },
      { text: d, options: { fontSize: 13 } }], M + 1.25, y, 8.5, 0.95);
    txt(s, who, M + 9.9, y, 2.1, 0.92, { fs: 13, italic: true, color: H.accent6, valign: "middle" });
  });
  txt(s, "Also: the website cpmodelai.github.io/docs (offline: docs/index.html) · docs/guides/QuickStart.docx and SetupGuide.docx · " +
    "the earlier decks in the git history.", M, 6.4, CW, 0.5, { fs: 12.5, color: H.accent6 });
  return s;
}

// =====================================================================================
// DECK 1: introduction, for everyone
// =====================================================================================
async function deckIntro() {
  const X = newDeck("Introduction to CPAT-AI", "Introduction to CPAT-AI  ·  WB CPAT Team  ·  " + DATE + "  ·  github.com/cpmodelai/cpat_ai");
  let s;

  X.section("Start");
  s = X.dark("01 · INTRODUCTION · FOR EVERYONE", "CPAT-AI: the Climate Policy Assessment Tool, readable and checked",
    "The World Bank-IMF CPAT rebuilt as readable Excel with a Python twin. For managers, country teams and developers: " +
    "what it is, what it covers, where it stands and what is new in 2.2.");
  const top = [["Why", "readable, correct, fast", fa.FaEye], ["What", "four modules; Excel and Python twins", fa.FaLayerGroup],
    ["Where it stands", "usable in country work", fa.FaCheckCircle], ["New in 2.2", "a light CPAT, any country, one data file", fa.FaStar]];
  for (let i = 0; i < top.length; i++) {
    const [t, d, Comp] = top[i], y = 1.3 + i * 1.3;
    await circ(X, s, Comp, 8.2, y, 0.75);
    txt(s, [{ text: t, options: { bold: true, fontSize: 20, color: "FFFFFF", breakLine: true } },
      { text: d, options: { fontSize: 14, color: H.lt2 } }], 9.15, y - 0.05, 3.7, 0.9, { valign: "middle" });
  }
  s.addNotes("The introduction for anyone new to CPAT-AI. The other three decks go deeper: 02 country work, 03 developing, 04 Python.");

  X.section("Why CPAT-AI");
  s = X.slide("WHY CPAT-AI", "Climate-policy advice rests on CPAT's numbers");
  const why = [["Readable", "Every row named, with its unit and source; short formulas; one formula per row, dragged across the years.", fa.FaEye],
    ["Correct", "Every bug of CPAT 1.0 fixed, with a cell plan to fix CPAT 1.0 itself; every issue kept as it is and tracked.", fa.FaCheckCircle],
    ["Fast", "Many countries and scenarios at once from the MT; a new fuel, year or scenario is a paste, not a rebuild.", fa.FaBolt]];
  for (let i = 0; i < 3; i++) {
    const [t, d, Comp] = why[i], x = M + i * 4.1;
    card(X, s, x, 1.7, 3.9, 3.6, H.lt2, t);
    await circ(X, s, Comp, x + 0.3, 1.95, 0.8);
    txt(s, t, x + 0.3, 2.95, 3.3, 0.5, { fs: 24, bold: true, color: H.dk2 });
    txt(s, d, x + 0.3, 3.5, 3.3, 1.7, { fs: 15 });
  }
  txt(s, [B("And checked twice: "), T("an independent Python model (Coded CPAT) reads the same data and replicates the workbook number for number.")],
    M, 5.65, CW, 0.5, { fs: 15 });

  s = X.slide("BETTER THAN CPAT 1.0", "Eight improvements");
  const imp = [["Human readable", "named rows, units, sources", fa.FaEye], ["Consistent", "one formula per row", fa.FaCheckCircle],
    ["LAMBDA or not", "plain formulas or named functions", fa.FaLayerGroup], ["Copy-pastable", "across years, scenarios, fuels", fa.FaCopy],
    ["Small and fast", "shared formulas, .xlsb working copies, light CPAT", fa.FaBolt], ["Many scenarios", "the MT runs countries x scenarios", fa.FaCubes],
    ["New interface", "Overview, Comparison, Climate and Fiscal views", fa.FaChartBar], ["Data editions", "Main (every country), public Default and Open", fa.FaDatabase]];
  for (let i = 0; i < imp.length; i++) {
    const [t, d, Comp] = imp[i], col = i % 4, row = Math.floor(i / 4), x = M + col * 3.07, y = 1.7 + row * 2.45;
    card(X, s, x, y, 2.87, 2.2, H.lt2, t);
    await circ(X, s, Comp, x + 0.25, y + 0.25, 0.65, row ? H.accent4 : H.accent1);
    txt(s, [{ text: t, options: { bold: true, fontSize: 17, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 13.5 } }],
      x + 0.25, y + 1.05, 2.45, 1.05);
  }

  picSlide(X, "BETTER THAN CPAT 1.0 · READABLE", "The model sheet reads like a table",
    "mitigation_layout.png", 2740, 597, "The Mitigation tab", "Tab Mitigation: settings left, macro variables on top, years to the right, scenario groups side by side; " + ILL, [
      [B("Settings on the left: "), T("each row's parameters (elasticities, base-year data) in named cells")],
      [B("Macro variables on top: "), T("year, scenario, deflators, GDP growth, read by every row below")],
      [B("Drag right: "), T("the base year is its own column; then one formula per row for every later year")],
      [B("Scenarios left to right: "), T("the scenario groups have the same rows and formulas; every row has a code, a unit and a source")],
    ], true);
  picSlide(X, "BETTER THAN CPAT 1.0 · FORMULAS", "One row, CPAT 1.0 against CPAT-AI",
    "formulas_cpat10_now.png", 2434, 678, "The same fuel-use row in CPAT 1.0 and CPAT-AI", "The same road fuel-use row: CPAT 1.0 above, CPAT-AI below; " + ILL, [
      [B("Short formulas: "), T("target 90 characters, at most 120; one formula per block")],
      [B("Plain or LAMBDA: "), T("plain cell formulas as CPAT 1.0, or named LAMBDA functions (FUELUSE, ...); since 2.1.3 no cell calls a LAMBDA that branches, so Excel finds no circular reference")],
      [B("The same numbers either way, "), T("and the same in Python")],
    ], true);

  statsSlide(X, "WHAT WE FOUND", "Rebuilding CPAT found hundreds of bugs and issues", [
    ["264", "legacy bugs found, every one fixed in CPAT-AI, each with a cell plan for CPAT 1.0"],
    ["184", "still open in CPAT 1.0 (468b): the fix plans are ready for the CPAT team (some fixed in 470, to confirm)"],
    ["12", "major issues: six of data (MId), six of method (MIm), for the team to decide first"],
    ["189", "other issues: replicated as CPAT 1.0 and tracked, never changed silently"],
    ["30", "prototype bugs, found mostly by the Python replication, all fixed"],
    ["15", "upgrades proposed (newer data, better methods), waiting for a decision"],
  ], "Counts from excel_ai/core/BUGS.md and ISSUES.md (register 2.2.4), generated at each release.");
  tableSlide(X, "WHAT WE FOUND · MAJOR ISSUES", "The twelve major issues, to decide first", [
    ["Code", "Issue", "Status"],
    ["MId1", "Proprietary tables need complete country coverage", "Open"],
    ["MId2", "Blank VAT cells in the IMF price dataset", "Open"],
    ["MId3", "Combustion emission factors use only the GAINS base and final factors; year-by-year paths are needed", "Open"],
    ["MId4", "Egypt GHG inventory: energy CH4 breaks after 2021 (calibrated to 2024, as legacy)", "Accepted"],
    ["MId5", "Fuel-use shock of 2023-2024 (replicated)", "Accepted"],
    ["MId6", "Pigouvian charges: 43 countries without an air value and 19 without road costs", "Open"],
    ["MIm1", "Fuel use grows with total GDP", "Accepted"],
    ["MIm2", "No partial adjustment of fuel use", "Accepted"],
    ["MIm3", "Average prices mix price and composition changes", "Accepted"],
    ["MIm4", "The GDP impulse", "Accepted"],
    ["MIm5", "Pigouvian netting", "Accepted"],
    ["MIm6", "VSL income elasticity by income group (0.8 high income to 1.5 low income)", "Accepted"],
  ], [1.2, 9.43, 1.5], "All replicated as CPAT 1.0 and tracked in ISSUES.md; a method change is the CPAT team's decision.",
  { fs: 13, rowH: 0.36, footY: 6.5 });

  X.section("What it covers");
  s = X.slide("WHAT IT COVERS", "Four modules in one workbook, in Excel and in Python");
  const mods = [["Mitigation", "The hub: energy prices, power, fuel use, emissions, revenue, GDP, welfare and efficient prices, 2022-2041", fa.FaIndustry, H.accent1],
    ["Distribution", "Households by decile: the cost of a policy and of how its revenue is used", fa.FaUsers, H.accent4],
    ["Air pollution", "PM2.5 and ozone: deaths averted and their value", fa.FaLungs, H.accent5],
    ["Transport co-benefits", "Congestion, accidents and road damage", fa.FaRoute, H.accent6]];
  for (let i = 0; i < 4; i++) {
    const [t, d, Comp, col] = mods[i], x = M + i * 3.07;
    card(X, s, x, 1.6, 2.87, 2.6, H.lt2, t);
    await circ(X, s, Comp, x + 0.25, 1.8, 0.65, col);
    txt(s, [{ text: t, options: { bold: true, fontSize: 16, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 13.5 } }],
      x + 0.25, 2.6, 2.4, 1.55);
  }
  const twins = [["One workbook, run from the MT", [
      [B("CPAT_v2.2.5_prebuild.xlsx: "), T("the four modules stitched together (no macros), nine countries inside")],
      [B("MT_v2.2.5.xlsm: "), T("the Multiscenario Tool, the only file with macros: activates CPAT, runs batches, stores results")],
      [B("CPAT_data.xlsx: "), T("every country's data, beside them in excel_ai/1. Latest Cpat/")]], fa.FaFileExcel],
    ["Two twins, the same numbers", [
      [B("Excel-AI is the specification: "), T("readable cells, for people to read and check")],
      [B("Coded CPAT (Python) "), T("replicates Excel-AI code for code (same version number); a Shiny app on the same policy page")]], fa.FaPython]];
  for (let i = 0; i < 2; i++) {
    const [t, items, Comp] = twins[i], x = M + i * 6.17;
    card(X, s, x, 4.45, 5.97, 2.4, i ? H.lt2 : H.lt2, t);
    await iconHead(X, s, Comp, x + 0.25, 4.6, t, { d: 0.5, w: 5, hs: 16, fill: i ? H.accent4 : H.accent1 });
    s.addText(bullets(items, { space: 4 }), { x: x + 0.25, y: 5.2, w: 5.5, h: 1.6, fontSize: 13, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }

  X.section("Status");
  statsSlide(X, "STATUS", "Excel and Python have been fully updated, and they match", [
    ["18,700+", "output codes equal in Excel and Python at release 2.0.3, every reference scenario (within 1e-9)"],
    ["69", "checks of the tests by policy (each policy alone against the baseline): all pass, Excel = Python (2.0.5)"],
    ["204", "countries with Pigouvian charges and air co-benefits from one Python-built store (2.2.3)"],
    ["9", "countries inside the standard CPAT 2.2.x; any other loaded from CPAT_data.xlsx by Refresh All"],
    ["2.2.x", "the same version in Excel-AI and Coded CPAT: Python replicates each Excel-AI release"],
    ["0", "circular references in Excel: no cell calls a branching LAMBDA (since 2.1.3), checked at every release"],
  ], "Release checks of 2.0.3 and 2.0.5; coded/CHANGELOG.md and CAVEATS.md; excel_ai/core/CHANGELOG.md 2.1.3-2.2.4. Python replicates each 2.2.x release (RELEASING.md).");

  s = X.slide("STATUS", "Development phase complete: CPAT is ready for country work");
  const ready = [
    [fa.FaFileExcel, "Excel CPAT 2.2.5", "Mitigation, Distribution, Air pollution and Transport co-benefits in one workbook; the MT for many scenarios; 2.2.0 released to main on 8 December"],
    [fa.FaPython, "Coded CPAT 2.2.x", "The same model in Python, with a Shiny app on the same policy page"],
    [fa.FaDatabase, "Data editions", "Main (the default: real data for every country), Default (public), Open (open sources only), EMM (Egypt, Morocco, Mexico)"],
    [fa.FaCheckDouble, "Tested", "Checks in two tiers (daily, weekly); Excel compared with Python and with legacy CPAT; an Excel smoke test at each release"],
  ];
  for (let i = 0; i < ready.length; i++) {
    const [Comp, h, d] = ready[i], y = 1.65 + i * 1.25;
    await circ(X, s, Comp, M, y, 0.9);
    txt(s, h, M + 1.2, y, 3.6, 0.9, { fs: 19, bold: true, color: H.dk2, valign: "middle" });
    txt(s, d, M + 4.9, y, 7.2, 0.9, { fs: 15.5, valign: "middle" });
  }
  s.addNotes("Where: the GitHub repository, branch dev; main holds the release (excel_ai/1. Latest Cpat, coded/). Known limits and assumptions: " +
    "excel_ai/core/ISSUES.md (major issues and assumptions), excel_ai/core/Legacy_differences.md (every difference from legacy CPAT that is not a bug fix).");

  s = X.slide("STATUS", "Key features of the new spreadsheet");
  const feats = [
    [fa.FaColumns, "One policy page", "Every policy on the User-defined page, sections A-F; settings in one list; pre-defined scenarios named by their policies"],
    [fa.FaBalanceScale, "Carbon pricing", "Carbon tax with coverage by sector and fuel, exemptions, ETS, benchmark-based instruments, CBAM products"],
    [fa.FaGasPump, "Subsidies and taxes", "Reform by price line, price controls, excises in any unit, VAT, a price build-up by fuel"],
    [fa.FaCalendarAlt, "Start and target years", "One timing rule; Linear or Constant after the target year"],
    [fa.FaBolt, "Power and transport", "Capacity targets and phase-outs by technology; road instruments by vehicle class"],
    [fa.FaLungs, "Co-benefits", "Air pollution and road externalities for every country; the Pigouvian charges; co-benefits in welfare"],
  ];
  for (let i = 0; i < feats.length; i++) {
    const [Comp, h, d] = feats[i], x = M + (i % 3) * 4.1, y = 1.6 + Math.floor(i / 3) * 2.6;
    card(X, s, x, y, 3.85, 2.4, H.lt2, h);
    await circ(X, s, Comp, x + 0.25, y + 0.25, 0.7);
    txt(s, h, x + 1.1, y + 0.25, 2.6, 0.7, { fs: 18, bold: true, color: H.dk2, valign: "middle" });
    txt(s, d, x + 0.25, y + 1.1, 3.35, 1.2, { fs: 14 });
  }
  s.addNotes("Also: non-energy taxes and subsidies by GHG category; green spending in the fiscal accounts, GDP and household incidence; " +
    "settings scenarios and settings runs; the current year beside the year of interest on the Overview; the VSL by income group (a major assumption).");

  s = X.slide("STATUS · HOW WE WORK", "A distributed work model, as business as usual in the old CPAT");
  card(X, s, M, 1.6, 6.0, 4.9, H.lt2, "how we work");
  txt(s, "How we work", M + 0.3, 1.8, 5.4, 0.5, { fs: 20, bold: true, color: H.dk2 });
  s.addText(bullets([
    "Development is distributed, close to business as usual in the old CPAT",
    "Country teams use CPAT in their work and report issues",
    "Every change through a pull request into dev; someone else approves it (each part has owners)",
    "Excel-AI: one build master, a weekly overnight build on a branch of dev (the builder rotates), a minor release to main every 1-2 weeks; Python aligned regularly",
    "New team rules and build process start the week of 30 November 2026",
  ], { space: 10 }), { x: M + 0.3, y: 2.4, w: 5.4, h: 4.0, fontSize: 16, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  card(X, s, M + 6.4, 1.6, CW - 6.4, 4.9, H.dk2, "imf");
  s.addImage({ data: await icon(fa.FaQuestionCircle, H.accent2), x: M + 6.75, y: 1.9, w: 0.8, h: 0.8 });
  txt(s, "Outstanding issue to discuss", M + 6.75, 2.85, 5.0, 0.5, { fs: 20, bold: true, color: "FFFFFF" });
  txt(s, "How to introduce CPAT-AI to the IMF: who presents it, to whom, and how the two institutions work on it together " +
    "(a country demonstration with the new Excel; IMF modules in CPAT).", M + 6.75, 3.45, 5.0, 2.8, { fs: 17, color: H.lt2 });
  s.addNotes("Details of the process: deck 03 (developing) and CONTRIBUTING_SHORT.md, RELEASING.md.");

  X.section("New in 2.2");
  s = X.slide("WHAT IS NEW IN 2.2", "CPAT-AI 2.2: lighter, any country, closer to the country team");
  const news = [
    [fa.FaFolderOpen, "One folder: 1. Latest Cpat", "CPAT_v2.2.5_prebuild.xlsx, MT_v2.2.5.xlsm (the only file with macros) and CPAT_data.xlsx side by side; the MT activates CPAT in place", H.accent1],
    [fa.FaGlobeAfrica, "Light CPAT, any country", "Nine countries inside (EGY, LBR, MAR, MEX, SEN, SLE, TJK, UGA, IDN); any other by its code on Control and Data > Refresh All", H.accent1],
    [fa.FaColumns, "User-defined page A-F", "A carbon pricing · B subsidies and energy taxes · C power · D road transport · E non-energy, methane, efficiency · F expenditure", H.accent1],
    [fa.FaChartBar, "Overview and Precalculations", "CPAT's first tab is Overview (was Dashboard); every pre-calculation on tab Precalculations; two live scenarios by default", H.accent4],
    [fa.FaIndustry, "New instruments", "ETS and feebates by sector, CBAM products as fuel use in tool mode; Measures (SISEPUEDE); air co-benefits for every country", H.accent4],
    [fa.FaLanguage, "Your language, currency, units", "CPAT Lite in French, Arabic, Spanish and Russian (drafts); local currency and energy units; the MT's Tailor to country", H.accent4],
  ];
  for (let i = 0; i < news.length; i++) {
    const [Comp, h, d, col] = news[i], x = M + (i % 3) * 4.1, y = 1.6 + Math.floor(i / 3) * 2.6;
    card(X, s, x, y, 3.85, 2.4, H.lt2, h);
    await circ(X, s, Comp, x + 0.25, y + 0.25, 0.7, col);
    txt(s, h, x + 1.1, y + 0.25, 2.6, 0.7, { fs: 17, bold: true, color: H.dk2, valign: "middle" });
    txt(s, d, x + 0.25, y + 1.05, 3.35, 1.3, { fs: 13.5 });
  }

  tableSlide(X, "WHAT IS NEW IN 2.2 · RELEASE BY RELEASE", "From 2.2.0 to 2.2.5", [
    ["Version", "Date", "What changed"],
    ["2.2.0", "24 Nov", "Released to main on 8 December. Overview (then Dashboard): GDP impact and deaths averted by cause; User-defined: ETS and feebates by sector; Tajikistan and Uganda added"],
    ["2.2.1", "9 Dec", "Egypt country work: settings static, a Precalculations tab; legacy 470 defaults as settings scenario L470; the MT's Dashboard renamed Overview; CBAM process-emission switches"],
    ["2.2.2", "11 Dec", "The comprehensive round: no emissions calibration by default; every pre-calculation on Precalculations; two live scenarios at activation; CPAT Lite"],
    ["2.2.3", "12 Dec", "Air pollution and transport co-benefits of every country in the standalone workbook; CBAM products as fuel use in tool mode; CPAT Lite in four languages"],
    ["2.2.4", "13 Dec", "The standard CPAT is the light one: nine countries inside, every country's data in a file beside it, Data > Refresh All for any other"],
    ["2.2.5", "Dec", "The full version in the names (MT_v2.2.5.xlsm, CPAT_v2.2.5_prebuild.xlsx), one data file CPAT_data.xlsx; the decisions of 14 December (CHANGELOG)"],
  ], [1.2, 1.2, 9.73], "Source: excel_ai/core/CHANGELOG.md (one row per release, with the version of every module).",
  { fs: 13, rowH: 0.55, footY: 6.45 });

  s = X.slide("WHAT COMES NEXT", "Functions still to add");
  const later = [
    [fa.FaIndustry, "ETS and CBAM module", "Started in 2.1: ETS and feebates by sector (section A) and CBAM products, as fuel use in tool mode (2.2.3); downstream pricing to follow"],
    [fa.FaSeedling, "Public (green) investment", "Started in 2.1: F3 green spending, F5 Measures (SISEPUEDE); non-energy cuts to carry a cost through the measures (decided 14 December)"],
    [fa.FaPercent, "Cost of capital (derisking)", "Policies that lower the cost of capital of clean investment; C3 guarantees are on the page, not yet in the model"],
    [fa.FaTools, "Tailoring", "For Policy Crediting, GHG accounting and other uses (language, currency and units: done in 2.1)"],
    [fa.FaHandshake, "IMF modules", "We could work with the IMF to add their modules for different things"],
  ];
  for (let i = 0; i < later.length; i++) {
    const [Comp, h, d] = later[i], y = 1.6 + i * 1.02;
    await circ(X, s, Comp, M, y, 0.8, i === 4 ? H.accent4 : H.accent1);
    txt(s, h, M + 1.1, y, 4.0, 0.8, { fs: 18, bold: true, color: H.dk2, valign: "middle" });
    txt(s, d, M + 5.2, y, 6.9, 0.8, { fs: 14.5, valign: "middle" });
  }
  s.addNotes("The FTT technology models remain a separate track.");

  X.section("Documentation");
  await cardsSlide(X, "DOCUMENTATION", "Everything is written down, for people and for the AI", [
    ["The website", ["cpmodelai.github.io/docs (offline: docs/index.html)", "Methodology, the model block by block, Excel-AI, Python"], fa.FaGlobe, H.accent1],
    ["Bugs and cell plans", ["Every legacy bug with its cell plan (cells, formula now, new formula)", "excel_ai/bugs_and_legacy/"], fa.FaBug, H.accent5],
    ["The codes map", ["Every input, output and variable code, shared by Excel and Python", "In excel_ai/core/"], fa.FaBook, H.accent4],
    ["Guides and rules", ["QuickStart and SetupGuide, in docs/guides/", "How we work: the CONTRIBUTING and RELEASING files (root)"], fa.FaFileAlt, H.dk2],
  ], [B("Where it is: "), T("the model in excel_ai/1. Latest Cpat/; bugs and issues in excel_ai/core/BUGS.md and ISSUES.md; the Python twin in coded/ (app: Run_CPAT_App.bat); the decks in docs/presentations/.")],
  { ts: 17, fs: 13.5 });

  X.section("Close");
  otherDecks(X, 1);
  s = X.dark("NEXT STEPS", "From 2.2.5 on dev to the next release",
    "Repository github.com/cpmodelai/cpat_ai · documentation cpmodelai.github.io/docs · start with excel_ai/1. Latest Cpat/MT_v2.2.5.xlsm");
  darkList(X, s, ["Test 2.2.5 in Excel 365: the smoke test, every country", "Python replicates 2.2.x, so the versions match",
    "Release dev to main; then a minor release every 1-2 weeks", "The team decides the major issues, then the upgrades",
    "Cell plans into CPAT 1.0; modules grown with experts"], { fs: 15 });

  return X.write("01_CPAT-AI_Introduction_latest.pptx");
}

// =====================================================================================
// DECK 2: user guide for country work
// =====================================================================================
async function deckCountry() {
  const X = newDeck("User guide: CPAT-AI for country work", "User guide: CPAT-AI for country work  ·  WB CPAT Team  ·  " + DATE + "  ·  CPAT 2.2.5");
  let s;

  X.section("Start");
  s = X.dark("02 · USER GUIDE · FOR COUNTRY TEAMS", "Using CPAT-AI for country work", [
    "Get CPAT and the MT from one folder, 1. Latest Cpat",
    "Activate it, tailor it and slice it to your country",
    "Enter scenarios and settings; read the dashboards",
    "Run many scenarios with the MT and its macros",
  ]);
  s.addImage({ data: await icon(fa.FaGlobeAfrica, H.accent2), x: 9.6, y: 2.0, w: 2.6, h: 2.6 });
  s.addNotes("For country economists and analysts. No knowledge of git, Python or VBA is needed. The other decks: 01 introduction, " +
    "03 developing CPAT-AI, 04 Python.");

  s = X.slide("THE BIG PICTURE", "Three files do the work: CPAT, the MT and the data");
  const files = [
    [fa.FaFileExcel, "CPAT_v2.2.5_prebuild.xlsx", "the model", H.accent1, [
      "One workbook: Mitigation with Distribution, Air pollution and Transport co-benefits inside",
      "One country and up to four scenarios at a time; results on its Overview",
      "Where you enter policies (User-defined, Pre-defined) and settings",
      "No macros: ordinary Excel"]],
    [fa.FaCogs, "MT_v2.2.5.xlsm", "the Multiscenario Tool", H.accent4, [
      "The control panel, and the only file with macros",
      "Activates CPAT in place; tailors it to a country; slices it",
      "Runs many countries x scenarios, stores every result as values and compares them"]],
    [fa.FaDatabase, "CPAT_data.xlsx", "the data", H.accent5, [
      "Every country's data (the default edition, Main), no version in its name",
      "CPAT reads it by Power Query from the same folder (Data > Refresh All)",
      "Keeps CPAT light: nine countries inside, the others beside it"]],
  ];
  for (let i = 0; i < 3; i++) {
    const [Comp, f, sub, col, items] = files[i], x = M + i * 4.1;
    card(X, s, x, 1.6, 3.9, 4.45, H.lt2, f);
    await circ(X, s, Comp, x + 0.25, 1.8, 0.65, col);
    txt(s, [{ text: f, options: { bold: true, fontSize: 16, color: H.dk2, fontFace: "Courier New", breakLine: true } },
      { text: sub, options: { fontSize: 13.5, color: col, bold: true } }], x + 1.05, 1.8, 2.8, 0.75);
    s.addText(bullets(items, { space: 7 }), { x: x + 0.25, y: 2.75, w: 3.4, h: 3.2, fontSize: 14, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }
  note(X, s, "Rule of thumb: you edit policies in CPAT; you press buttons in the MT. For one country and a few scenarios, CPAT alone is enough.", 6.25);

  s = X.slide("INSIDE CPAT", "Four modules, developed apart, stitched into one workbook");
  const mods = [["Mitigation", "the hub: prices, energy, emissions, revenue, GDP"], ["Distribution", "households by decile"],
    ["Air pollution", "deaths and welfare"], ["Transport co-benefits", "congestion, accidents, road damage"]];
  mods.forEach(([t, d], i) => {
    const y = 1.7 + i * 1.15;
    card(X, s, M, y, 4.0, 0.95, i === 0 ? H.accent1 : H.lt2, "module " + t);
    txt(s, [{ text: t, options: { bold: true, fontSize: 16, color: i === 0 ? "FFFFFF" : H.dk2, breakLine: true } },
      { text: d, options: { fontSize: 13, color: i === 0 ? "FFFFFF" : H.dk1 } }], M + 0.2, y, 3.7, 0.95, { valign: "middle" });
    s.addShape(X.pres.shapes.LINE, { x: M + 4.0, y: y + 0.475, w: 0.5, h: 0, line: { color: H.accent6, width: 1.5 } });
  });
  s.addShape(X.pres.shapes.LINE, { x: M + 4.5, y: 2.175, w: 0, h: 3.45, line: { color: H.accent6, width: 1.5 } });
  s.addShape(X.pres.shapes.LINE, { x: M + 4.5, y: 3.4, w: 0.5, h: 0, line: { color: H.accent6, width: 1.5, endArrowType: "triangle" } });
  card(X, s, 5.6, 2.6, 2.8, 1.6, H.dk2, "unified");
  txt(s, [{ text: "CPAT_v2.2.5_prebuild.xlsx", options: { bold: true, fontSize: 14, color: "FFFFFF", breakLine: true } },
    { text: "one workbook, built by build_unified.py at every release", options: { fontSize: 13, color: H.lt2 } }],
  5.75, 2.6, 2.5, 1.6, { valign: "middle", align: "center" });
  s.addText(bullets([
    "Each module has its own folder, builder, checks, version and releases/: one person or one AI session can change it without touching the others.",
    "Modules talk only through named export blocks of Mitigation, by code.",
    "At a release the builder stitches them into CPAT_v<version>_prebuild.xlsx in excel_ai/1. Latest Cpat/, and Coded CPAT is checked number for number against it.",
  ], { space: 10 }), { x: 8.8, y: 1.7, w: 3.95, h: 4.8, fontSize: 14, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  s.addNotes("Exports: Mitigation section 11 for Distribution and Transport co-benefits, section 15 for Air pollution. The MT activates the unified CPAT.");

  X.section("Get it");
  s = X.slide("WHERE TO GET IT", "Get CPAT from the GitHub repository");
  step(X, s, M, 1.65, 6.0, 1, "Ask for access", "A GitHub account with access to github.com/cpmodelai/cpat_ai (ask the CPAT team).");
  step(X, s, M, 2.65, 6.0, 2, "Get a copy on your laptop (once)", [T("Easiest: GitHub Desktop, File > Clone repository, into "), CODE("C:\\Users\\<you>\\Repos"), T(". Setup guide: docs/guides/SetupGuide.docx.")], { h: 1.1 });
  step(X, s, M, 3.85, 6.0, 3, "Keep it up to date", [T("Double-click "), CODE("SyncRepo.bat"), T(" in tools\\git\\ (or Fetch / Pull in GitHub Desktop) before each session.")], { h: 1.1 });
  step(X, s, M, 5.05, 6.0, 4, "Just the files?", "On github.com, open excel_ai/1. Latest Cpat: its README links the three files (Download raw file). Fine for a quick look; you will not get updates.", { h: 1.2 });
  card(X, s, M + 6.4, 1.6, CW - 6.4, 4.75, H.lt2, "which files");
  txt(s, "Which files?", M + 6.7, 1.8, 5.2, 0.45, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    [B("Everything you need: "), CODE("excel_ai/1. Latest Cpat/"), T(": CPAT_v2.2.5_prebuild.xlsx, MT_v2.2.5.xlsm, CPAT_data.xlsx.")],
    [B("Activate there: "), T("open MT_v2.2.5.xlsm in that folder (next slides).")],
    [B("Older versions: "), T("each module's releases/ folder keeps the newest; the others are in the git history and its tags.")],
    [B("Documentation: "), T("cpmodelai.github.io/docs (the website), and the decks in docs/presentations/.")],
  ], { space: 10 }), M + 6.7, 2.35, 5.2, 3.9, { fs: 14 });
  note(X, s, "The newest work is on the branch dev (in GitHub Desktop: Current branch, dev); main holds the last release.", 6.5, 0.45);

  s = X.slide("FIND YOUR WAY · THE FOLDERS", "One folder for users: excel_ai/1. Latest Cpat");
  card(X, s, M, 1.6, 7.2, 4.55, H.lt2, "1. Latest Cpat");
  await circ(X, s, fa.FaStar, M + 0.25, 1.8, 0.65, H.accent1);
  txt(s, [{ text: "excel_ai/1. Latest Cpat/", options: { bold: true, fontSize: 18, color: H.dk2, breakLine: true } },
    { text: "the three files, always side by side", options: { fontSize: 13.5, color: H.accent1, bold: true } }], M + 1.05, 1.8, 5.9, 0.8);
  [["CPAT_v2.2.5_prebuild.xlsx", "the latest CPAT, the unified workbook, unactivated (nine countries inside)"], ["MT_v2.2.5.xlsm", "the Multiscenario Tool (macros)"],
    ["CPAT_data.xlsx", "every country's data, read by CPAT's Data > Refresh All"],
    ["CPAT_v2.2.5_<n>s.xlsb, old/", "what the MT writes here when it activates: yours, never tracked by git"]].forEach(([f, d], i) => {
    const y = 2.8 + i * 0.78;
    txt(s, [{ text: f, options: { fontFace: "Courier New", bold: true, fontSize: 14, color: H.dk2, breakLine: true } },
      { text: d, options: { fontSize: 13.5 } }], M + 0.3, y, 6.7, 0.72);
  });
  const others = [["non-english/", "CPAT Lite in French, Arabic, Spanish and Russian: drafts for a native speaker's review", H.accent4],
    ["build/, checks/, vb-files/", "The MT's builder, its checks and its VBA: for the development team", H.accent6],
    ["unified/releases/", "The all-country CPAT of the release (every country inside; large), and CPAT Lite in English", H.accent5]];
  others.forEach(([f, d, col], i) => {
    const y = 1.6 + i * 1.55;
    card(X, s, M + 7.45, y, CW - 7.45, 1.4, H.lt2, f);
    txt(s, [{ text: (i < 2 ? "1. Latest Cpat/" : "excel_ai/") + f, options: { bold: true, fontSize: 14.5, color: col, breakLine: true } },
      { text: d, options: { fontSize: 13 } }], M + 7.65, y + 0.12, CW - 7.85, 1.2);
  });
  note(X, s, "The old names are gone: 1. Latest/, 2. Active workbooks/, CPAT_Latest.xlsx, MT_Latest.xlsm, Data_Latest.xlsx. The version is in each name; the data file has none.", 6.4, 0.5);

  s = X.slide("FIND YOUR WAY · GIT-IGNORED", "Your activated files are \"git-ignored\": what that means");
  txt(s, "Git is the system that keeps the team's shared copy of the repository in step: SyncRepo.bat downloads everyone's changes " +
    "and uploads yours. A git-ignored file is one git deliberately does not look at: what the MT writes in 1. Latest Cpat (the .xlsb, old/).",
  M, 1.55, CW, 0.85, { fs: 16 });
  const gi = [
    [fa.FaShieldAlt, "Safe", "A team update never overwrites your activated files; Reset and Stash leave them alone."],
    [fa.FaUserSecret, "Private", "Your workbooks (which may hold real, confidential data) are never uploaded to GitHub."],
    [fa.FaCloudUploadAlt, "Not backed up", "If your laptop dies, they are gone. Keep copies of important work on OneDrive or SharePoint."],
    [fa.FaShareAlt, "Not shared", "Colleagues do not see them. To share, send the file (a sliced one: slide 12)."],
    [fa.FaSyncAlt, "Not upgraded", "A new release does not change your copy: activate again. The earlier one moves to old/."],
  ];
  for (let i = 0; i < gi.length; i++) {
    const [Comp, h, t] = gi[i], y = 2.55 + i * 0.8;
    await iconHead(X, s, Comp, M, y, h, { d: 0.55, w: 2.2, hs: 16, fill: i < 2 ? H.accent1 : H.accent5 });
    txt(s, t, M + 3.0, y + 0.02, 9.1, 0.55, { fs: 15, valign: "middle" });
  }
  s.addNotes("Technically: .gitignore lists excel_ai/1. Latest Cpat/*.xlsb, excel_ai/1. Latest Cpat/old/ and the Excel lock files; " +
    "ResetToMain.bat runs git clean -fd, which never deletes ignored files.");

  s = X.slide("BEFORE YOU START", "What you need on your laptop");
  const need = [
    [fa.FaWindows, "Excel 365, 64-bit", "On Windows. The full workbook is large; 64-bit Excel and 16 GB of memory help."],
    [fa.FaUnlock, "Macros allowed for the MT", "Open MT_v2.2.5.xlsm, press Enable Content. If Excel blocks it: right-click the file, Properties, tick Unblock."],
    [fa.FaDatabase, "The data", "CPAT_data.xlsx, beside CPAT: the default edition Main (real data, every country). Anything shared outside the Bank uses a public edition (Default or Open)."],
    [fa.FaClock, "Some patience", "Activation takes several minutes; a run of many scenarios longer. Estimate run time tells you first."],
  ];
  for (let i = 0; i < need.length; i++) {
    const [Comp, h, t] = need[i], x = M + (i % 2) * 6.15, y = 1.65 + Math.floor(i / 2) * 2.35;
    card(X, s, x, y, 5.95, 2.1, H.lt2, h);
    await iconHead(X, s, Comp, x + 0.25, y + 0.25, h, { w: 4.8 });
    txt(s, t, x + 0.25, y + 1.0, 5.45, 1.0, { fs: 14.5 });
  }
  s.addNotes("Six data tables are proprietary (Balances, EnergyCons, Prices_dom, IO_GTAP, HHSurvey, Tran_Scatter). " +
    "Do not send a workbook with the full data outside the team without checking.");

  X.section("Activate and tailor");
  s = X.slide("ACTIVATION", "Activate: turn the released files into your working CPAT");
  step(X, s, M, 1.65, 6.4, 1, "Sync, then open the MT", [T("Run SyncRepo.bat. Open "), CODE("excel_ai/1. Latest Cpat/MT_v2.2.5.xlsm"), T("; Enable Content.")]);
  step(X, s, M, 2.65, 6.4, 2, "Go to tab Macros, check the settings", "Live scenarios (2-4, 2 by default: how many scenarios CPAT shows side by side; fewer = faster), Last year (2035 by default, up to 2041), Formulas (leave Mix).", { h: 1.1 });
  step(X, s, M, 3.85, 6.4, 3, "Press Activate Unified", "The MT opens CPAT_v2.2.5_prebuild.xlsx beside it, fills the years, adds the scenario groups, recalculates and saves CPAT_v2.2.5_<n>s.xlsb in the same folder.", { h: 1.2 });
  step(X, s, M, 5.15, 6.4, 4, "Work in the .xlsb from now on", "Next time open CPAT_v2.2.5_<n>s.xlsb (and the MT) from 1. Latest Cpat. Then pick the country on CPAT's Overview.", { h: 1.1 });
  card(X, s, M + 6.8, 1.6, CW - 6.8, 4.9, H.lt2, "why activate");
  txt(s, "Why activate?", M + 7.1, 1.8, 4.6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    "The released files are kept small: formulas for the first years only, one scenario group. Activation builds the full workbook on your laptop.",
    ".xlsb (binary) files open and save much faster than .xlsx.",
    "When: once, and again after each new release (the MT's Control shows the version).",
    "Another country: type its code on CPAT's Control (Countries to load) and press Data > Refresh All; Update data (tab Macros) reloads the tables from the MT's chosen source.",
    "Do not edit the activated file to keep a change in the model: model changes go through the team.",
  ], { space: 8 }), M + 7.1, 2.3, 4.6, 4.1, { fs: 13.5 });

  s = X.slide("TAILOR TO YOUR COUNTRY", "Tailor CPAT to your country: language, currency, units");
  step(X, s, M, 1.65, 6.4, 1, "Pick the country", "The first country of the MT Overview's Countries list. Beside it: its language, currency, exchange rate and main energy units (defaults from tab Localisation; you can change them).", { h: 1.3 });
  step(X, s, M, 3.05, 6.4, 2, "Press Tailor to country", "The MT writes them into the activated CPAT: the User-defined page's labels, the display currency and the energy units.", { h: 1.1 });
  step(X, s, M, 4.25, 6.4, 3, "Enter policies in your units", "Excises in any unit (a Unit drop-down per excise line of section B), money in the local currency. The model still computes in USD and its own units.", { h: 1.3 });
  card(X, s, M + 6.8, 1.6, CW - 6.8, 4.9, H.lt2, "good to know");
  await iconHead(X, s, fa.FaLanguage, M + 7.1, 1.8, "Good to know", { w: 3.8 });
  txt(s, bullets([
    [B("Languages: "), T("English, with draft Spanish, French, Russian and Arabic labels; ready-made CPAT Lite files per language in 1. Latest Cpat/non-english/ (reviews by native speakers to come).")],
    [B("Results do not change "), T("with the display: the checks compare every output code under each choice.")],
    [B("Quick: "), T("Tailor to country calculates manually while it writes, then recalculates once.")],
    [B("Also on the MT: "), T("Apply language, Spot rate, Convert inputs.")],
  ], { space: 8 }), M + 7.1, 2.6, 4.6, 3.8, { fs: 13.5 });

  X.section("Slice");
  s = X.slide("SLICE CPAT FOR YOUR COUNTRY · 1 OF 3", "Why slice? Smaller, faster, easier to share");
  const why = [["9 countries", "inside the standard CPAT (EGY, LBR, MAR, MEX, SEN, SLE, TJK, UGA, IDN); CPAT_data.xlsx beside it has every country"],
    ["7 tables", "hold most of the size: Balances, EnergyCons, IO_GTAP, HHSurvey, Prices_dom, EF_PM, Tran_Scatter"],
    ["2 dials", "make CPAT lighter: the countries kept, and the number of live scenarios (2, 3 or 4)"]];
  why.forEach(([n, l], i) => {
    const x = M + i * 4.1;
    card(X, s, x, 1.6, 3.85, 2.2, H.lt2, n);
    txt(s, n, x + 0.25, 1.75, 3.4, 0.7, { fs: 30, bold: true, color: H.accent1 });
    txt(s, l, x + 0.25, 2.5, 3.4, 1.25, { fs: 13.5 });
  });
  txt(s, "What slicing does", M, 4.05, 6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    "Deletes the rows of every other country from the seven large data tables",
    "Keeps regional aggregates (e.g. GTAP regions) and rows without a country, so lookups still work",
    "CPAT's country picker then lists only the countries kept",
    "Leaves the model, scenarios and settings as they are: your country's numbers do not change",
  ], { space: 4 }), M, 4.5, 6.0, 2.4, { fs: 13.5 });
  txt(s, "What it does not do", M + 6.4, 4.05, 6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    "It cannot be undone in that file: to add a country back, list it on the MT's Overview and Activate Unified again (or Refresh All its rows)",
    "It does not make the file public: your country's real data are still inside",
    "It does not cut the smaller tables (Power, WEO, GHGs, ...): they keep every country",
  ], { space: 4 }), M + 6.4, 4.5, 5.7, 2.4, { fs: 13.5 });
  s.addNotes("Light CPAT (standard since 2.2.4): CPAT holds a few countries and reads any other from CPAT_data.xlsx by Power Query (Control: Countries to load; Data > Refresh All).");

  s = X.slide("SLICE CPAT FOR YOUR COUNTRY · 2 OF 3", "Slice in four steps, all in the MT");
  step(X, s, M, 1.65, 6.2, 1, "List your country on the MT's Overview", "Countries and scenarios to run: type your country (e.g. Senegal) as the only country. Delete the others.", { h: 1.0 });
  step(X, s, M, 2.8, 6.2, 2, "Choose the number of scenarios", "Tab Macros, Live scenarios: 2, 3 or 4 (2 is the default).", { h: 1.0 });
  step(X, s, M, 3.95, 6.2, 3, "Press Reduce to countries", [T("Tab Macros, section Countries; before or after Activate Unified (not activated yet: it activates first). CPAT keeps only your country, is saved, and a copy is written beside it: "), CODE("CPAT_<ISO3>_<n>s.xlsb"), T(".")], { h: 1.2 });
  step(X, s, M, 5.25, 6.2, 4, "Pick the country in CPAT", "CPAT's Overview: the country picker lists only the countries kept. Check the Current situation tiles look right.", { h: 1.0 });
  card(X, s, M + 6.6, 1.6, CW - 6.6, 4.9, H.lt2, "make it stick");
  txt(s, "Make it stick", M + 6.9, 1.8, 5, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    [B("Keep data for: Overview countries "), T("(tab Macros, under Reduce to countries): Reduce sets it, so every later Activate Unified keeps your countries. All countries, then Activate Unified: every country back.")],
    [B("Update data, Rows to load: Country "), T("loads only the chosen country's rows: faster.")],
    [B("A few countries? "), T("List them all on the Overview: Reduce keeps each (the copy is named after them, e.g. CPAT_SEN-SLE_3s.xlsb).")],
    [B("Name it: "), T("the copy CPAT_<ISO3>_<n>s.xlsb is the file to keep and share.")],
  ], { space: 9 }), M + 6.9, 2.3, 5.0, 4.1, { fs: 13.5 });

  s = X.slide("SLICE CPAT FOR YOUR COUNTRY · 3 OF 3", "Sharing a one-country CPAT");
  table(X, s, [
    ["You want to…", "Do this"],
    ["Send CPAT to a colleague in the Bank", "Send the sliced copy CPAT_<ISO3>_<n>s.xlsb (and MT_v2.2.5.xlsm with CPAT_data.xlsx only if they will run batches or reload data)"],
    ["Send it to a government counterpart", "Check with the team first: real data from proprietary sources are inside. Outside the Bank use a public edition (Default; open editions are planned for sharing)"],
    ["Add a second country later", "List both on the MT's Overview, Activate Unified (Keep data for keeps both), then Reduce to countries for the named copy"],
    ["Move to a new CPAT release", "Sync, open the new MT_v<version>.xlsm, list your country, Reduce to countries (it activates), then re-enter your scenario"],
    ["Keep a safe copy", "Copy the file to OneDrive or SharePoint: the files the MT writes are not backed up"],
  ], M, 1.6, CW, [4.0, CW - 4.0], { fs: 14, rowH: 0.66, boldFirst: true });
  note(X, s, "Tip: keep your scenario as a column of tab Pre-defined (slide 16). A column can be copied into a new release in one paste.", 6.15);

  X.section("Use CPAT");
  s = X.slide("FIND YOUR WAY · INSIDE CPAT", "CPAT's tabs, in the order you use them");
  const tabs = [
    ["Overview", "Start and end here: country, scenarios, year of interest; the key results and charts; links to the scenario pages. Beside it: User-defined (your policy package, sections A-F) and Pre-defined (one column per scenario)", H.accent1],
    ["OUTPUTS ›", "Comparison (scenarios side by side) · Climate (diagnostic) · Fiscal (macro-fiscal diagnostic) · Output Data (every result, by code)", H.accent4],
    ["ADVANCED ›", "Control (version; Countries to load) · Settings (assumptions shared by all scenarios) · Precalculations (derived values) · Manual Inputs · Mappings", H.accent5],
    ["CALCS ›", "Mitigation · Distribution · Transport · AirPollution (and their checks): the model itself, read like a table. Look, do not touch", H.accent6],
    ["OTHER MODULES ›", "PolicyCharts (the numbers the page's charts show) · Locale (language, currency, units)", H.accent6],
    ["DATA ›", "The data tables (Balances, Prices, GHGs, …): refreshed from CPAT_data.xlsx (Data > Refresh All) or by the MT's Update data", H.accent6],
  ];
  tabs.forEach(([n, t, col], i) => {
    const y = 1.55 + i * 0.75;
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x: M, y, w: 2.5, h: 0.6, rectRadius: 0.06, fill: { color: col }, line: { color: col } });
    txt(s, n, M, y, 2.5, 0.6, { fs: 15, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, t, M + 2.75, y, CW - 2.75, 0.6, { fs: 14.5, valign: "middle" });
  });
  card(X, s, M, 6.15, CW, 0.75, "FFF9C4", "key");
  s.addShape(X.pres.shapes.RECTANGLE, { x: M + 0.25, y: 6.33, w: 0.45, h: 0.38, fill: { color: "FFF59D" }, line: { color: "BFA900" } });
  txt(s, "Lemon cells are inputs: type there. Grey cells come from the model. Struck-through items are not yet in the model. Tab groups (…›) are just dividers.", M + 0.9, 6.2, CW - 1.1, 0.65, { fs: 13.5, valign: "middle" });

  s = X.slide("ENTER A SCENARIO · 1 OF 3", "Your own policy package: tab User-defined");
  shot(s, "user_defined.png", M, 1.55, 6.2, 1060, 600, "The User-defined page", null);
  txt(s, "Tab User-defined, section A; " + ILL + ": the 2.2 page has sections A-F (next slide)", M, 5.15, 6.2, 0.3, { fs: 11, italic: true, color: H.accent6 });
  txt(s, bullets([
    [B("1 Name it. "), T("Selection name (pickers, up to 28 characters) and short name (charts, up to 12).")],
    [B("2 Pick its settings. "), T("Settings scenario: DEF, USR, HPR, LPR or L470 (the Settings slide).")],
    [B("3 Fill the sections A-F "), T("(next slide). Each instrument has a start year and a target year.")],
    [B("4 Watch the charts and information cells "), T("beside each section (e.g. the price build-up by line): they update as you type.")],
    [B("5 Show it. "), T("It is scenario 2, \"User defined scenario\": pick it on the Overview.")],
  ], { space: 9 }), M + 6.5, 1.6, CW - 6.5, 4.6, { fs: 14 });
  note(X, s, "Prices are in real US$ unless you tailored CPAT to a local currency. Hover over a cell's note for its meaning and unit.", 6.2);

  tableSlide(X, "ENTER A SCENARIO · 2 OF 3", "The User-defined page, section by section", [
    ["Section", "What you set"],
    ["A Carbon pricing", "A1 carbon tax (path, coverage table by sector and fuel); A2 exemptions phase-out; A3 ETS (cap path, % auctioned, the model's ETS and the EU border charge on CBAM exports); ETS and feebates by sector (intensity-based ETS, sector feebates)"],
    ["B Subsidy reform and energy taxes", "B1-B3 timing of subsidy reform, price controls and additional excises; the table by price line (a Unit drop-down per excise) with the price build-up; B4 VAT normalisation; B5 producer subsidies"],
    ["C Power", "C1 power capacity by technology (new investment, phase-outs, caps); C2 power purchase agreements; C3 guarantees (wind and solar)"],
    ["D Road transport", "D1 instruments by vehicle class (passenger, freight, 2-3 wheeler): vehicle feebate, EV purchase subsidy, distance-based charge, registration taxes, VAT and customs"],
    ["E Non-energy, methane, efficiency", "E1 non-energy taxes and subsidies (USD/tCO2e); E2 energy efficiency regulations; E3 methane fee (fugitive, fossil-fuel supply)"],
    ["F Expenditure policy", "F1 use of revenues (a warning when the shares do not add to 100%); F2 targeted transfers; F3 green spending; F4 charging-station subsidy; F5 Measures (SISEPUEDE)"],
  ], [3.6, 8.53], "Above A: the scenario's names and its settings scenario. Model choices (power model, elasticities, CBAM tool mode) are on tab Settings, not on the page; charts beside each section update as you type.",
  { fs: 13.5, rowH: 0.6, footY: 6.35 });

  s = X.slide("ENTER A SCENARIO · 3 OF 3", "Several packages: tab Pre-defined, one column per scenario");
  table(X, s, [
    ["Scenario ID", "BASE", "P1", "P2", "P3", "P4 …", "U1 …"],
    ["Name", "Baseline", "User defined scenario", "CO2 tax $10-50 + feebates", "Carbon tax $50", "e.g. Subsidy removal + transfers", "yours"],
    ["Role", "always scenario 1", "linked to User-defined", "preset", "preset", "presets named by their policies", "add as many as you like"],
  ], M, 1.6, CW, [1.6, 1.4, 1.9, 2.05, 1.6, 2.2, CW - 10.75], { fs: 13, rowH: 0.5 });
  txt(s, "Add a scenario", M, 3.35, 6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    "Copy the last column one to the right",
    "Give it an ID, a selection name and a short name",
    "Change the lemon cells (the policy values)",
    "Run? Yes if the MT should run it in a batch",
    "Pick it on the Overview as scenario 2, 3 or 4",
  ], { space: 6 }), M, 3.8, 6.0, 2.7, { fs: 14.5 });
  txt(s, "Good practice for country work", M + 6.4, 3.35, 6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets([
    "Leave BASE as it is: everything is measured against it",
    "Build your package on User-defined, then copy it into a new Pre-defined column to keep it",
    "Use clear names: they appear on every chart and in the MT",
    "The MT keeps its own copy of this table (its tab Scenarios); Sync scenarios sends it to CPAT",
  ], { space: 6 }), M + 6.4, 3.8, 5.7, 2.9, { fs: 14.5 });
  s.addNotes("The presets also include CBAM readiness, revenue raising, deep decarbonization, clean air and transport packages " +
    "(pre-defined table, data/inputs/scenarios_excel_ai.csv).");

  s = X.slide("SETTINGS", "Settings: the assumptions every scenario shares");
  txt(s, "Policies say what the government does. Settings say how the world and the model behave: existing taxes and ETS, price controls, " +
    "baseline subsidy phase-outs, elasticities, international prices, and more. They live on tab Settings, one row each.", M, 1.55, CW, 0.85, { fs: 15.5 });
  [["DEF", "Default", "The CPAT settings as shipped. Leave this column alone."], ["USR", "User defined", "Your own: type country-specific values in this column."],
    ["HPR LPR", "High, low prices", "High or low international energy prices (blank = as DEF)."],
    ["L470", "Legacy 470", "The defaults of legacy CPAT 1.0pre_470 (2.2.1), the differences flagged."]].forEach(([c, n, t], i) => {
    const x = M + i * 3.07;
    card(X, s, x, 2.55, 2.87, 2.0, H.lt2, c);
    txt(s, c, x + 0.2, 2.7, 1.2, 0.6, { fs: c.length > 4 ? 17 : 28, bold: true, color: i === 1 ? H.accent5 : H.accent1 });
    txt(s, n, x + 1.3, 2.75, 1.5, 0.5, { fs: 15, bold: true, color: H.dk2, valign: "middle" });
    txt(s, t, x + 0.2, 3.4, 2.5, 1.1, { fs: 13.5 });
  });
  txt(s, bullets([
    [B("Choose per scenario: "), T("each scenario names its settings code (User-defined: Settings scenario; Pre-defined: row SettingsScenario), so the same policy can run under high and under low prices.")],
    [B("The value in use "), T("is on tab Precalculations (2.2.4). Changing a setting changes the baseline too (when the baseline uses that code): check the Climate and Fiscal diagnostics again.")],
    [B("Display options live here too, "), T("e.g. the Total Effective Carbon Price (TECP) instead of the Total Carbon Price on the sector chart.")],
  ], { space: 8 }), M, 4.8, CW, 1.9, { fs: 14.5 });

  s = X.slide("READ THE RESULTS", "Where the answers are");
  shot(s, "dashboard_top.png", M, 1.6, 6.4, 1577, 372, "The top of CPAT's Overview", "CPAT's Overview (was Dashboard), top (public data); " + ILL);
  table(X, s, [
    ["Tab", "Use it for"],
    ["Overview", "One country, its scenarios, one year: emissions, revenue, households, health"],
    ["Climate", "The country diagnostic before any policy: where emissions come from"],
    ["Fiscal", "The fiscal starting point: subsidies, energy revenue, effective carbon rates"],
    ["Comparison", "Choosing between packages: levels and changes vs the baseline"],
    ["Output Data", "Every number, by code, to copy into your own tables"],
  ], M + 6.7, 1.6, CW - 6.7, [1.5, CW - 8.2], { fs: 13, rowH: 0.62, boldFirst: true });
  txt(s, bullets([
    "Pick the country, scenarios 2-4 and the year of interest on the Overview; every chart follows",
    "Output Data and the MT's StoredResults hold the numbers for your report",
  ], { space: 6 }), M, 3.6, 6.4, 1.6, { fs: 14 });
  note(X, s, "Charts look empty? Excel has not finished calculating: wait, or press F9. Copy charts into Word or PowerPoint as pictures to freeze them.", 5.95);

  X.section("The dashboards");
  picSlide(X, "DASHBOARDS · 1 OF 4", "The Overview: one country, its scenarios, one year",
    "dashboard.png", 1577, 1092, "The CPAT Overview", "The Overview, was Dashboard (public data); " + ILL, [
      [B("Pickers: "), T("country (the countries loaded), scenarios 2-4 (1 is the baseline; 2 the User defined scenario), the year of interest beside the current year")],
      [B("Current situation: "), T("tiles for GHG, per capita, NDC gap, explicit fossil fuel subsidies, the Total Carbon Price (TCP), net energy imports")],
      [B("Scenarios table: "), T("emissions, revenue, bottom decile, deaths averted, welfare (with transport co-benefits)")],
      [B("Over time, and one policy scenario: "), T("carbon price by component, households by decile, revenue by fuel, GDP impact, deaths averted by cause, net welfare")],
      [B("Links "), T("to the User-defined and Pre-defined pages")],
    ], false, { space: 6, fs: 13.5 });
  s = X.slide("DASHBOARDS · 1 OF 4", "Energy prices against the efficient price");
  shot(s, "prices.png", M, 1.7, CW, 1576, 237, "Energy prices and externalities by fuel and sector",
    "Bottom of the Overview: liquid fuels, coal, natural gas and electricity, each on its own unit axis; " + ILL);
  [["Left: energy prices by fuel and sector", "Supply cost, existing taxes and VAT, new policies, for the chosen scenario. Black diamond: the end-user price."],
    ["Right: externalities by fuel and sector", "Climate, air pollution and road costs. Red diamond: the efficient price, all externalities included."],
    ["Read the gap", "Where the black diamond sits below the red one, energy is under-priced: the case for the policy."]].forEach(([t, d], i) => {
    const x = M + i * 4.1;
    card(X, s, x, 4.0, 3.9, 2.4, H.lt2, t);
    txt(s, [{ text: t, options: { bold: true, fontSize: 16, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 14 } }], x + 0.25, 4.15, 3.4, 2.15);
  });
  picSlide(X, "DASHBOARDS · 2 OF 4", "Comparison: the live scenarios side by side",
    "comparison.png", 1577, 1091, "The Comparison tab", "Tab Comparison (OUTPUTS); " + ILL, [
      [B("Key results table: "), T("each indicator as a level and as a change vs the baseline, for every scenario")],
      [B("Over time: "), T("carbon price, CO2 emissions, additional revenue, GDP effect, one line per scenario")],
      [B("Where the change comes from: "), T("carbon price by component, emission cuts by sector, revenue by fuel, GDP decomposition")],
      [B("Use it to "), T("choose between packages: which cuts most, raises most, costs least")],
    ]);
  picSlide(X, "DASHBOARDS · 3 OF 4", "Climate Diagnostic: where the emissions come from",
    "climate.png", 1576, 1029, "The Climate Diagnostic", "Tab Climate (OUTPUTS); " + ILL + ": its G20 peers are now region and income group", [
      [B("Headline tiles: "), T("GHG per capita, carbon intensity, NDC gap, coal and renewables in power, fossil share")],
      [B("Emissions and targets: "), T("GHG by gas, CO2 by sector, the NDC path; GHG per capita against the region's and the income group's averages (2.1.2)")],
      [B("Energy system: "), T("primary energy by fuel, the power mix, energy prices by fuel, household energy by decile")],
      [B("Use it for "), T("the country diagnostic before any policy")],
    ]);
  s = X.slide("DASHBOARDS · 4 OF 4", "Macro-Fiscal Diagnostic: the fiscal starting point");
  shot(s, "fiscal.png", M, 1.5, 10.4, 1576, 583, "The Macro-Fiscal Diagnostic", null);
  txt(s, "Tab Fiscal; " + ILL, M + 10.6, 1.5, 1.5, 0.8, { fs: 11, italic: true, color: H.accent6 });
  [["Headline tiles", "Explicit energy subsidies, import dependence, energy revenue net of subsidies, GDP growth, effective carbon rate, energy trade balance."],
    ["Four charts", "GDP and population growth; energy tax revenue by fuel; energy revenue and subsidies over time; effective carbon rates by sector."],
    ["Use it for", "the fiscal case: how much revenue is at stake and where carbon is under-priced today."]].forEach(([t, d], i) => {
    const x = M + i * 4.1;
    card(X, s, x, 5.5, 3.9, 1.4, H.lt2, t);
    txt(s, [{ text: t, options: { bold: true, fontSize: 14, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 12.5 } }], x + 0.2, 5.56, 3.5, 1.3);
  });

  X.section("The MT");
  s = X.slide("THE MT", "The MT: run and compare many scenarios");
  table(X, s, [
    ["MT tab", "What it is for"],
    ["Overview", "The countries and scenario IDs to run; Run scenarios; Tailor to country; status; results at a glance (was Dashboard)"],
    ["Macros", "The buttons and their settings: activation, data, scenarios, run time, countries"],
    ["Localisation", "Each country's language, currency, exchange rate and energy units (defaults, editable)"],
    ["Scenarios", "The master scenario table (as CPAT's Pre-defined); Run? flags; Sync scenarios sends it to CPAT"],
    ["StoredResults", "Every run, stored as values (one row per output, year and scenario)"],
    ["Comparison", "The stored scenarios side by side"],
    ["OneCountry · ManyCountries · OneScenario", "Graphs of stored runs: one country over scenarios, countries side by side, one run in detail"],
    ["Indicators · Control", "The indicators stored; the version and the modules"],
  ], M, 1.55, CW, [3.6, CW - 3.6], { fs: 13.5, rowH: 0.5, boldFirst: true });
  note(X, s, "Stored results are values: they do not change when you edit CPAT later. That is what makes them safe to compare and to report.", 6.25);

  s = X.slide("THE MT · A BATCH RUN", "Run a batch in five steps");
  const flow = [
    [fa.FaListUl, "List", "Countries and scenario IDs on the MT's Overview (e.g. Senegal: BASE, P1, P2, P3)"],
    [fa.FaExchangeAlt, "Sync", "Edited the MT's Scenarios tab? Press Sync scenarios (tab Macros)"],
    [fa.FaStopwatch, "Estimate", "Estimate run time: how long the batch will take"],
    [fa.FaPlay, "Run", "Run scenarios (Overview): CPAT calculates each, the MT stores the results"],
    [fa.FaChartBar, "Compare", "Comparison, OneCountry, ManyCountries, OneScenario; optional .csv"],
  ];
  for (let i = 0; i < flow.length; i++) {
    const [Comp, h, t] = flow[i], x = M + i * 2.45;
    card(X, s, x, 1.7, 2.25, 3.6, H.lt2, h);
    await circ(X, s, Comp, x + 0.72, 1.9, 0.8);
    txt(s, (i + 1) + ". " + h, x + 0.15, 2.85, 1.95, 0.45, { fs: 17, bold: true, color: H.dk2, align: "center" });
    txt(s, t, x + 0.15, 3.35, 1.95, 1.9, { fs: 13, align: "center" });
    if (i < flow.length - 1) s.addShape(X.pres.shapes.RIGHT_ARROW, { x: x + 2.27, y: 3.3, w: 0.16, h: 0.35, fill: { color: H.accent6 }, line: { color: H.accent6 } });
  }
  txt(s, bullets([
    "The baseline is run once per country and stored; the MT runs the scenarios in groups of the live scenarios (2-4 at a time). Reduce to countries keeps the files small.",
    "Results go to StoredResults; with Save results to .csv = Yes (tab Macros, Run settings) also to CPAT-AI_StoredResults.csv beside the MT.",
    "ETS scenarios are solved automatically (the permit price that meets the cap), so they take longer.",
  ], { space: 5 }), M, 5.5, CW, 1.45, { fs: 13.5 });

  s = X.slide("THE MT · ITS MACROS", "Every button, what it does and when");
  table(X, s, [
    ["Button (tab)", "What it does", "When"],
    ["Activate Unified (Macros)", "Prepares CPAT from the release: years to Last year, live scenario groups, recalculation; saves CPAT_v2.2.5_<n>s.xlsb beside the MT", "Once, and after each new release"],
    ["Update data (Macros)", "Loads the data tables into CPAT from the chosen source (Data source; Rows to load: Country or All countries)", "When the data change, or for another country"],
    ["Tailor to country (Overview)", "Writes the first country's language, currency, rate and energy units into CPAT", "After activation, for a country team"],
    ["Sync scenarios (Macros)", "Writes the MT's Scenarios tab into CPAT", "After editing the MT's Scenarios tab"],
    ["Estimate run time (Macros)", "Times one recalculation and estimates the batch", "Before a long run"],
    ["Reduce to countries (Macros)", "Keeps only the Overview's countries in the large data tables; saves a copy CPAT_<ISO3>_<n>s", "To slice for your country"],
    ["Expand advanced outputs (Macros)", "Fills the advanced rows of Output Data across every year", "When you need those rows over time"],
    ["Run scenarios (Overview)", "Runs every country x scenario listed and stores the results", "For batches and reports"],
  ], M, 1.5, CW, [3.1, 6.2, CW - 9.3], { fs: 12.5, rowH: 0.53, boldFirst: true });
  txt(s, "Settings above each button on tab Macros: Live scenarios, Last year, Formulas · Data source, Rows to load · Keep data for · Save results to .csv. " +
    "Localisation macros also: Apply language, Spot rate, Convert inputs.", M, 6.45, CW, 0.5, { fs: 12.5, italic: true, color: H.accent6 });

  s = X.slide("THE DATA", "Data editions: which numbers are in your CPAT");
  const eds = [
    ["Main", "The default: the full real dataset for every country (CPAT 1.0pre_468b, Enerdata balances from 470). CPAT_data.xlsx holds it; nine countries are inside CPAT.", H.accent1],
    ["EMM", "Main restricted to Egypt, Morocco and Mexico, so it can be shared with them.", H.accent4],
    ["Default and Open", "Public: Default replaces the proprietary tables; Open holds openly licensed sources only. For anything shared outside.", H.accent5],
  ];
  eds.forEach(([n, t, col], i) => {
    const x = M + i * 4.1;
    card(X, s, x, 1.6, 3.85, 2.5, H.lt2, n);
    txt(s, n, x + 0.25, 1.8, 3.4, 0.55, { fs: 21, bold: true, color: col });
    txt(s, t, x + 0.25, 2.4, 3.4, 1.65, { fs: 13.5 });
  });
  txt(s, bullets([
    [B("Choose: "), T("in CPAT, Control's Countries to load and Data > Refresh All; in the MT, tab Macros, Data source, then Update data (Rows to load: Country, or All countries before a run over many countries).")],
    [B("Real data stay inside the team: "), T("anything shared outside the Bank uses a public edition.")],
    [B("Your own numbers? "), T("Do not overwrite the data tabs: use the settings (USR column) or the scenario inputs, and record the source.")],
    [B("Spotted a data problem? "), T("Tell the team: data problems are registered as issues and fixed in the shared data, for every user.")],
  ], { space: 8 }), M, 4.35, CW, 2.5, { fs: 14.5 });

  X.section("In practice");
  s = X.slide("IN PRACTICE", "A country mission, start to finish");
  const rec = [
    ["Get CPAT", "Sync; open MT_v2.2.5.xlsm in excel_ai/1. Latest Cpat and Activate Unified"],
    ["Tailor and slice", "Your country first on the MT's Overview; Tailor to country; Reduce to countries"],
    ["Check the baseline", "Climate and Fiscal diagnostics against national statistics (emissions, subsidies, revenue)"],
    ["Adjust settings", "Country-specific assumptions in the USR column; set the scenarios to USR"],
    ["Build scenarios", "User-defined for drafting; keep each package as a Pre-defined column"],
    ["Run and store", "MT: list the scenario IDs, Run scenarios; every run stored as values"],
    ["Report", "Overview, Comparison and the MT's graphs; numbers from Output Data or StoredResults"],
    ["Keep and share", "Copy the sliced CPAT and the MT to OneDrive; report anything odd to the team"],
  ];
  rec.forEach(([h, t], i) => step(X, s, M + (i < 4 ? 0 : 6.2), 1.65 + (i % 4) * 1.2, 5.9, i + 1, h, t, { h: 1.0, fs: 13.5 }));

  s = X.slide("WHEN THINGS GO WRONG", "Common problems and quick fixes");
  table(X, s, [
    ["Problem", "Fix"],
    ["The buttons do nothing", "Macros are off: Enable Content; or right-click the file, Properties, Unblock. Only the MT has macros"],
    ["Excel is slow or runs out of memory", "Reduce to countries; fewer live scenarios (2 or 3); close other workbooks; 64-bit Excel"],
    ["Charts are empty or #N/A", "Calculation not finished: wait or press F9; check the country is picked on the Overview (and loaded: Refresh All)"],
    ["The MT cannot find CPAT or the data", "Keep MT_v2.2.5.xlsm, CPAT_v2.2.5_prebuild.xlsx and CPAT_data.xlsx in the same folder (1. Latest Cpat); activate again"],
    ["Excel reports circular references", "Use 2.1.3 or later (it removes them); otherwise tell the team the cell the status bar names"],
    ["A country is not in the picker", "Type its code on Control (Countries to load), then Data > Refresh All"],
    ["SyncRepo complains about a file", "You saved a tracked file (e.g. CPAT_v2.2.5_prebuild.xlsx). Work on the activated .xlsb or copies"],
    ["A number looks wrong", "Tell the CPAT team with the country, scenario, tab and cell: it is checked against the bug and issue registers"],
  ], M, 1.5, CW, [3.9, CW - 3.9], { fs: 13, rowH: 0.56, boldFirst: true });

  X.section("More");
  otherDecks(X, 2);
  s = X.dark("IN SHORT", "Sync, activate, tailor, slice, scenario, run", [
    "Get the files: SyncRepo.bat; everything is in excel_ai/1. Latest Cpat",
    "MT_v2.2.5.xlsm → Activate Unified → work in CPAT_v2.2.5_<n>s.xlsb (yours, git-ignored, back it up)",
    "Your country first on the MT's Overview: Tailor to country, then Reduce to countries",
    "Policies on User-defined (A-F) / Pre-defined; assumptions in Settings (USR)",
    "Batches and stored results: the MT's Run scenarios",
  ]);
  s.addImage({ data: await icon(fa.FaRoute, H.accent2), x: 9.6, y: 2.0, w: 2.6, h: 2.6 });

  return X.write("02_CPAT-AI_CountryWork_latest.pptx");
}

// =====================================================================================
// DECK 3: user guide for developing CPAT-AI
// =====================================================================================
async function deckDev() {
  const X = newDeck("User guide: developing CPAT-AI", "User guide: developing CPAT-AI  ·  WB CPAT Team  ·  " + DATE + "  ·  github.com/cpmodelai/cpat_ai");
  let s;

  X.section("Start");
  s = X.dark("03 · USER GUIDE · FOR DEVELOPERS, PEOPLE AND AI AGENTS", "Developing CPAT-AI with Claude, Copilot and GitHub",
    "Where things are, how to develop with an AI assistant, the rules and checks, and how a change gets into a release.");
  const steps = [["Find", "the repository's folders and key files", fa.FaFolderOpen], ["Develop", "with Claude Code or GitHub Copilot", fa.FaRobot],
    ["Check", "rules, checks in two tiers, no circularity", fa.FaCheckDouble], ["Share", "a branch, a PR into dev, a review", fa.FaCodeBranch]];
  for (let i = 0; i < steps.length; i++) {
    const [t, d, Comp] = steps[i], y = 1.3 + i * 1.3;
    await circ(X, s, Comp, 8.2, y, 0.75);
    txt(s, [{ text: t, options: { bold: true, fontSize: 20, color: "FFFFFF", breakLine: true } }, { text: d, options: { fontSize: 14, color: H.lt2 } }],
      9.15, y - 0.05, 3.7, 0.9, { valign: "middle" });
  }
  s.addNotes("A practical guide. The detail is in README.md, AGENTS.md, CONTRIBUTING_SHORT.md, CONTRIBUTING.md, RELEASING.md and the website; this deck points to them.");

  await cardsSlide(X, "WHAT IS NEW FOR DEVELOPERS · NEW RULES FROM 30 NOVEMBER 2026", "Since 2.1: one working branch, owners, two tiers of checks", [
    ["dev is the working branch", ["Every change through a PR into dev", "main holds the release; a minor release every 1-2 weeks"], fa.FaCodeBranch, H.accent1],
    ["Someone else approves", ["The owner of the part you changed (.github/CODEOWNERS)", "Squash and merge"], fa.FaUserCheck, H.accent4],
    ["Checks in two tiers", ["run_checks.py daily (about 15-20 minutes) and weekly (several hours)"], fa.FaCheckDouble, H.accent5],
    ["No circular references", ["NORMS 3l: no cell calls a branching LAMBDA; three gates"], fa.FaShieldAlt, H.dk2],
  ], [B("Every finished task "), T("ends with an entry in its project's CAVEATS.md and the token line of tools/agent/token_usage.py.")], { ts: 17, fs: 13.5 });

  X.section("The repository");
  s = X.slide("THE REPOSITORY", "Seven folders: know where each thing lives");
  const folders = [
    ["excel_ai/", "Excel-AI: 1. Latest Cpat/ (the files people use, the MT's builder), the modules, unified/, core/ (rules, logs, tools)"],
    ["coded/", "Coded CPAT: the Python model and its Shiny app, the twin of the Excel model"],
    ["data/", "All data, as editions (Main default, Default, Open, EMM), the catalogue, the data scripts"],
    ["docs/", "The website's sources, the decks (presentations/), the Word guides (guides/)"],
    ["tools/", "git/ (SyncRepo, ResetToMain, StashChanges), publish/, prop_data/, docs/, agent/ (token use)"],
    ["research/", "Country work only (country_work/<country>/, e.g. the Egypt study)"],
    ["(archive)", "Moved to the private repository cpmodelai/cpat_other: the record up to 2.0.6, the legacy workbooks"],
  ];
  for (let i = 0; i < folders.length; i++) {
    const [f, d] = folders[i], col = i % 2, row = Math.floor(i / 2), x = M + col * 6.15, y = 1.6 + row * 1.2;
    card(X, s, x, y, 5.95, 1.08, H.lt2, "folder " + f);
    await circ(X, s, fa.FaFolderOpen, x + 0.2, y + 0.24, 0.6);
    txt(s, [{ text: f, options: { bold: true, fontSize: 16, color: H.dk2, fontFace: "Courier New", breakLine: true } },
      { text: d, options: { fontSize: 12.5 } }], x + 0.95, y + 0.07, 4.85, 0.98);
  }
  txt(s, [B("At the root: "), T("README.md (start here), AGENTS.md (what the AI reads first), CONTRIBUTING_SHORT.md, CONTRIBUTING.md, RELEASING.md; .github/CODEOWNERS.")],
    M + 6.15, 5.25, 5.95, 1.0, { fs: 13.5 });

  tableSlide(X, "THE REPOSITORY", "The key human-readable files, and where they are", [
    ["What", "File", "Where"],
    ["Start here", "README.md; docs/guides/QuickStart.docx", "root, docs/guides"],
    ["How we work (short, full)", "CONTRIBUTING_SHORT.md, CONTRIBUTING.md, RELEASING.md", "root"],
    ["Who approves what", "CODEOWNERS", ".github/"],
    ["The rules (norms)", "NORMS.md", "excel_ai/core/ · coded/"],
    ["Legacy bugs (fixed) and issues (kept)", "BUGS.md, ISSUES.md", "excel_ai/core/"],
    ["The to-do list; design questions", "TODO.md; DESIGN_QUESTIONS.md", "excel_ai/core/ · coded/"],
    ["What was done, task by task", "CAVEATS.md, CHANGELOG.md", "excel_ai/core/ · coded/"],
    ["Every code and input", "CPAT-AI_CodesMap_latest.xlsx", "excel_ai/core/"],
    ["Bug book, cell plans, tracker", "Legacy_CPAT_Bugs_v*.docx, cell_plans/, Tracking_Legacy_Bugs_v*.xlsx", "excel_ai/bugs_and_legacy/"],
    ["Data editions and tables", "README.md, editions.csv, catalog.csv", "data/"],
  ], [3.6, 5.3, 3.23], "The .md files are plain text: GitHub shows them formatted, and the AI reads the same files, so people and AI follow the same rules.",
  { fs: 13, rowH: 0.4, mono: [false, true, false], footY: 6.5 });

  await cardsSlide(X, "THE REPOSITORY · DATA", "Data come in editions; real data stay inside", [
    ["Main", ["The default: every country, real values (CPAT 1.0pre_468b; Enerdata balances from 470)", "data/Main; the release ships it as CPAT_data.xlsx"], fa.FaGlobeAfrica, H.accent1],
    ["EMM", ["Main restricted to Egypt, Morocco and Mexico", "Shareable with them"], fa.FaDatabase, H.accent5],
    ["Default and Open", ["Default: public tables and estimates for the six proprietary tables", "Open: openly licensed sources only (Coded CPAT online)"], fa.FaGlobe, H.accent4],
    ["The rule", ["Never put real data in anything shared outside: decks, the website, the app, emails", "The repository is private; what is published uses Default or Open"], fa.FaLock, H.dk2],
  ], [B("Proprietary tables: "), T("Balances, EnergyCons, Prices_dom, IO_GTAP, HHSurvey, Tran_Scatter. data/editions.csv lists every edition; data/README.md explains them.")],
  { ts: 17, fs: 13.5 });

  picSlide(X, "THE REPOSITORY · DOCUMENTATION", "The website: the documentation in one place",
    "website_home.png", 2100, 1290, "The documentation website", "cpmodelai.github.io/docs (offline: docs/index.html); " + ILL, [
      [B("Home: "), T("start here, the four decks, recent changes")],
      [B("Methodology: "), T("the CPAT method")],
      [B("CPAT-AI Model: "), T("each block of the model, shared by Excel and Python")],
      [B("CPAT Excel-AI: "), T("the workbooks, bugs and issues, how to use them")],
      [B("CPAT Python: "), T("Coded CPAT: quick start, testing, every equation")],
      [B("Built by GitHub Actions "), T("from docs/ (never committed)")],
    ]);

  s = X.slide("GETTING SET UP · ONCE", "What you need on your laptop");
  [["GitHub account", "with two-factor authentication and write access to cpmodelai/cpat_ai (ask an admin)"], ["Git and GitHub Desktop", "installed; see docs/guides/SetupGuide.docx; your name and email in git"],
    ["The repos", "repo-tools' CloneRepos.bat puts every repo in C:\\Users\\<you>\\Repos"], ["Excel 365", "macros enabled for the MT (MT_v<version>.xlsm)"],
    ["GitHub Copilot app", "from the Microsoft Store, signed in with GitHub"], ["Claude", "an account on claude.ai with Claude Code, connected to GitHub"]].forEach(([t, d], i) => {
    step(X, s, M + (i % 2) * 6.15, 1.75 + Math.floor(i / 2) * 1.5, 5.9, i + 1, t, d, { h: 1.2, fs: 14 });
  });
  txt(s, "Python (optional): conda env create -f coded/environment.yml, or coded/Run_CPAT_App.bat for the app.", M, 6.4, CW, 0.4, { fs: 13, italic: true, color: H.accent6 });

  X.section("Developing with AI");
  s = X.slide("DEVELOPING WITH AI", "Two assistants, one set of rules");
  const tools = [
    ["GitHub Copilot app", fa.FaLaptopCode, H.accent4, ["Runs locally on your laptop, on your copy of the repo",
      "Pick Claude models (Sonnet everyday, Opus for hard work)", "Interactive mode: it asks before it acts",
      "Credits: you get USD 19; type /context to see what a session has used"]],
    ["Claude Code", fa.FaCloud, H.accent1, ["Runs in the cloud (claude.ai/code) on a fresh clone of the repo",
      "Works on its own claude/... branch and opens a PR into dev", "Good for long tasks: builds, checks, releases",
      "In our experience Claude credits seem to last longer (we are not sure why)"]],
  ];
  for (let i = 0; i < 2; i++) {
    const [t, Comp, col, items] = tools[i], x = M + i * 6.15;
    card(X, s, x, 1.6, 5.95, 4.2, H.lt2, t);
    await circ(X, s, Comp, x + 0.3, 1.85, 0.7, col);
    txt(s, t, x + 1.2, 1.95, 4.5, 0.5, { fs: 22, bold: true, color: H.dk2 });
    s.addText(bullets(items, { space: 10 }), { x: x + 0.3, y: 2.8, w: 5.4, h: 2.9, fontSize: 15, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }
  txt(s, [B("Both read AGENTS.md first, "), T("which sends them to NORMS.md, BUGS.md, ISSUES.md and TODO.md: the AI follows the same rules as people and logs what it did.")],
    M, 6.1, CW, 0.6, { fs: 14 });

  s = X.slide("GITHUB COPILOT · LOCAL MODE", "Run Copilot on the repo itself, not on a worktree");
  shot(s, "copilot_checkout.png", M, 1.65, 6.6, 1000, 480, "Copilot workspace selector with Current checkout highlighted",
    "Under the prompt box: (1) the workspace selector, (2) Current checkout. Screenshot: GitHub, MIT License");
  await circ(X, s, fa.FaExclamationTriangle, 7.6, 1.7, 0.6, H.accent5);
  txt(s, "Choose Current checkout", 8.35, 1.75, 4.4, 0.5, { fs: 20, bold: true, color: H.dk2 });
  txt(s, bullets([
    "New worktree (the default) makes a hidden copy of the repo in another folder for each session. Your Excel, SyncRepo.bat and GitHub Desktop never see it, and work there is easily lost.",
    "Current checkout edits C:\\Users\\<you>\\Repos\\cpat_ai directly: what Copilot changes is what you open, test and push.",
    "Add the repo once: + next to Projects, Open folder, pick Repos\\cpat_ai.",
    "Old worktrees piling up? repo-tools\\Advanced\\PruneWorktrees.bat removes them (it warns first).",
  ], { space: 9 }), 7.6, 2.5, 5.15, 4.2, { fs: 14 });

  picSlide(X, "GITHUB COPILOT · EVERY SESSION", "Set up a Copilot session in three clicks",
    "copilot_addproject.png", 1300, 400, "Adding a project folder in the Copilot app", "+ next to Projects, then Open folder. Screenshot: GitHub, MIT License", [
      [B("1 Project: "), T("Repos\\cpat_ai, added once; then + next to it for a new session")],
      [B("2 Workspace: "), T("Current checkout (previous slide), on your own branch")],
      [B("3 Model: "), T("switch Auto off; Claude Sonnet for everyday work, Claude Opus for hard problems")],
      [B("4 Mode: "), T("Interactive, so it asks before it acts")],
      [B("Then: "), T("one task per prompt; read the Changes view before you keep anything")],
    ]);
  await cardsSlide(X, "CREDITS", "AI credits are limited: spend them well", [
    ["USD 19 to start", ["Copilot gives you USD 19 of AI credits", "Type /context to see what a session has used"], fa.FaCoins, H.accent5],
    ["Claude seems to last longer", ["In our experience Claude credits go further for the same work", "We are not sure why: compare with /context and the usage page"], fa.FaCloud, H.accent1],
    ["Save credits", ["Short, precise prompts; one task each", "Opus only for hard problems", "A new session for a new task"], fa.FaStar, H.accent4],
  ], [B("Record it: "), T("at the end of a task the agent runs python tools/agent/token_usage.py --task \"<name>\" and puts its line in the task's log entry (NORMS 6.6).")]);

  s = X.slide("CLAUDE CODE", "Claude Code works on a branch: get it into dev by a PR");
  const cc = [
    ["Start a session", "claude.ai/code, pick the cpmodelai/cpat_ai repository and the branch dev, describe the task."],
    ["Let it work", "It clones the repo, edits, runs the checks the change needs, and commits to its own claude/... branch."],
    ["Ask it to push and open a PR", "Nothing it does survives the session unless it is pushed: \"commit, push and open a PR into dev\"."],
    ["Check it, then ask for a review", "You started the session, so the PR is yours: read it, check it (a test, a run, the workbook), say so in the PR."],
    ["Someone else approves; squash and merge", "Overnight sessions: open the PR with auto-merge on. Then pull dev on your laptop."],
  ];
  cc.forEach(([t, d], i) => step(X, s, M, 1.65 + i * 0.98, 7.2, i + 1, t, d, { h: 0.95, fs: 13.5 }));
  card(X, s, 8.4, 1.65, 4.33, 4.7, H.dk2, "why dev");
  txt(s, [{ text: "Why the PR matters", options: { bold: true, fontSize: 20, color: "FFFFFF", breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "A branch nobody merges is invisible: the next session, Copilot and your colleagues all start from dev.", options: { fontSize: 14, color: H.lt2, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Two branches that drift apart end in merge conflicts, which are hardest in workbooks.", options: { fontSize: 14, color: H.lt2, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "So: small, single-topic PRs, merged the same day.", options: { fontSize: 14, bold: true, color: H.accent2 } }],
  8.7, 1.85, 3.8, 4.3);

  s = X.slide("SHARING WORK", "Pull before you start, push your branch when you stop");
  const loop = [["Pull dev", "get everyone's latest", fa.FaSyncAlt], ["Work", "on your branch, you or the AI", fa.FaRobot], ["Push, PR", "into dev, for review", fa.FaGithub]];
  for (let i = 0; i < 3; i++) {
    const [t, d, Comp] = loop[i], x = M + 0.2 + i * 2.15;
    await circ(X, s, Comp, x + 0.45, 1.75, 0.9, i === 1 ? H.accent4 : H.accent1);
    txt(s, [{ text: t, options: { bold: true, fontSize: 18, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 13 } }], x, 2.75, 1.8, 0.9, { align: "center" });
    if (i < 2) s.addShape(X.pres.shapes.LINE, { x: x + 1.5, y: 2.2, w: 0.75, h: 0, line: { color: H.accent6, width: 2, endArrowType: "triangle" } });
  }
  txt(s, bullets([
    "Pull at the start of every session, push at the end: work only on your laptop is lost to the team.",
    "Never commit the files Excel makes while a workbook is open (~$...), nor anything holding real data.",
    "A conflict on a generated .xlsb: take either side and activate again.",
  ], { space: 9 }), M, 4.0, 6.3, 2.6, { fs: 14 });
  const tl = [
    ["tools\\git (double-click)", "SyncRepo.bat: pull, commit and push (it still works on main: until it follows dev, use GitHub Desktop for branches). StashChanges.bat, ResetToMain.bat: put work aside, or start clean"],
    ["GitHub Desktop (the same, with buttons)", "Current branch: dev, then New branch; Fetch / Pull, Commit, Push, then Create Pull Request. Shows clashing files when a merge conflicts."],
    ["Or ask the AI", "\"Pull dev, branch, commit and push with a clear message, and open a PR into dev.\" It shows what it will commit: check it."],
  ];
  tl.forEach(([t, d], i) => {
    const y = 1.6 + i * 1.65;
    card(X, s, 7.2, y, 5.53, 1.52, H.lt2, t);
    txt(s, [{ text: t, options: { bold: true, fontSize: 15, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 12.5 } }], 7.4, y + 0.08, 5.15, 1.4);
  });

  tableSlide(X, "SHARING WORK · WHEN THINGS GO WRONG", "When git gets in the way", [
    ["Problem", "What to do"],
    ["Push rejected on dev", "You are on dev: create a branch from where you are (git checkout -b fix/<area>-<topic>) and push that"],
    ["A check fails on your PR", "Open the check on the PR page for its log; fix with a new commit on the same branch"],
    ["Conflicts with dev", "Merge dev into your branch (git fetch origin; git merge origin/dev); a file you do not know: ask its code owner"],
    ["Conflict in a generated .xlsb", "Take either side, then Activate again"],
    ["Local changes you do not want", "StashChanges.bat puts them aside; ResetToMain.bat starts clean"],
    ["A secret or private data committed", "Tell an admin at once: deleting it in a new commit does not remove it from the history"],
    ["Too many Copilot worktrees; still stuck", "repo-tools\\Advanced\\PruneWorktrees.bat; Git_Basics.docx, Git_Rescue_Cheat_Sheet.docx; or ask Claude"],
  ], [4.2, 7.93], null, { fs: 14, rowH: 0.56 });

  X.section("Rules and checks");
  s = X.slide("RULES", "Bugs, issues and norms");
  const bi = [
    ["Bug", "CPAT 1.0 does not compute what it means to (a wrong row, a unit twice).", "Never replicated: fixed, with a cell plan. BUGS.md", H.accent5],
    ["Issue", "CPAT 1.0 does what it means to, but the choice is open to question.", "Always replicated as CPAT 1.0, and tracked. ISSUES.md", H.accent4],
    ["Upgrade", "Newer data or a better method.", "Proposed and tracked (U codes); the team decides. Never silent.", H.accent1],
  ];
  for (let i = 0; i < 3; i++) {
    const [t, d, r, col] = bi[i], x = M + i * 4.1;
    card(X, s, x, 1.6, 3.9, 2.75, H.lt2, t);
    await circ(X, s, fa.FaBug, x + 0.25, 1.8, 0.6, col);
    txt(s, t, x + 1.0, 1.85, 2.7, 0.5, { fs: 22, bold: true, color: H.dk2 });
    txt(s, [{ text: d, options: { fontSize: 14, breakLine: true } }, { text: " ", options: { fontSize: 6, breakLine: true } },
      { text: r, options: { fontSize: 14, bold: true, color: H.dk2 } }], x + 0.25, 2.55, 3.45, 1.7);
  }
  txt(s, "Norms to know first (NORMS.md)", M, 4.6, 6, 0.4, { fs: 18, bold: true, color: H.dk2 });
  txt(s, bullets(["When in doubt, call it an issue: replicate it and ask.", "Never edit a released workbook: change the builder, build the next version.",
    "Same input names and codes in Excel and Python (e.g. CPLevelTarget)."]), M, 5.05, 6.0, 1.8, { fs: 14 });
  txt(s, bullets(["Short formulas (target 90 characters), CPAT colours: inputs lemon, codes light blue.",
    "Real data never leave the repository: shared files use a public edition.",
    "Every finished task is logged (CAVEATS.md, CHANGELOG.md) with its token line."]), 6.75, 5.05, 6.0, 1.8, { fs: 14 });

  s = X.slide("RULES · RAISING A BUG OR ISSUE", "Found something odd? Register it the same day");
  [["Check", "Is it already in BUGS.md or ISSUES.md? Search the code or the description."],
    ["Decide", "Bug (not what CPAT 1.0 means to do) or issue (open to question)? In doubt: an issue."],
    ["Register", "Ask the AI: \u201CRegister this as an issue, with the rows and an example.\u201D It goes in the register, which writes the tracker and BUGS.md / ISSUES.md."],
    ["Fix or track", "A bug is fixed in the next release, with a cell plan for CPAT 1.0; an issue is replicated and waits for a team decision."]].forEach(([t, d], i) =>
    step(X, s, M, 1.7 + i * 1.2, 7.4, i + 1, t, d, { h: 1.1, fs: 14 }));
  card(X, s, 8.6, 1.7, 4.13, 4.6, H.lt2, "codes");
  txt(s, [{ text: "The codes", options: { bold: true, fontSize: 18, color: H.dk2, breakLine: true } },
    ...bullets(["L: legacy bug", "M: prototype bug, CB: Python bug", "MId / MIm: major issue, data / method", "I: issue", "MD: major difference", "U: upgrade", "DOC: documentation bug"], { space: 4 })],
  8.85, 1.85, 3.7, 4.3, { fs: 14 });

  s = X.slide("CHECKS · TWO TIERS", "Two tiers of checks: test only what the change needs");
  const tiers = [["Daily", "about 15-20 minutes", "After a day's changes: a quick build of Mitigation, then check_quick, check_policies, check_views, and Coded CPAT's tests", H.accent1],
    ["Weekly", "several hours", "Once a week and before a release: the daily checks on the full release, every module, the unified workbook, the MT's macros, the all-country and cross-country runs, the legacy comparisons, the data checks", H.accent4]];
  tiers.forEach(([t, d, b, col], i) => {
    const x = M + i * 6.17;
    card(X, s, x, 1.6, 5.97, 2.9, H.lt2, t);
    txt(s, [{ text: t + "  ", options: { bold: true, fontSize: 22, color: col } }, { text: d, options: { fontSize: 15, italic: true, color: H.accent6 } }], x + 0.3, 1.75, 5.4, 0.55);
    txt(s, [CODE("python excel_ai/core/tools/run_checks.py " + t.toLowerCase())], x + 0.3, 2.35, 5.4, 0.4);
    txt(s, b, x + 0.3, 2.85, 5.4, 1.6, { fs: 14 });
  });
  txt(s, bullets([
    [B("One report: "), T("excel_ai/core/checks/run_checks_<tier>_report.md (PASS, FAIL or TIMEOUT, the time, the tail of a failure). run_checks.py list shows every check and its tier.")],
    [B("Run unattended: "), T("one command in the background, no polling; one heavy LibreOffice job at a time (about 15 GB of memory).")],
    [B("Triage a failure first: "), T("the machine (out of memory, a leftover soffice), then the check, then the model; rerun only what failed.")],
  ], { space: 8 }), M, 4.75, CW, 2.1, { fs: 14 });

  s = X.slide("CHECKS · NORMS 3l", "Circular references: how we prevent them");
  card(X, s, M, 1.55, CW, 1.45, H.lt2, "lesson");
  txt(s, [B("The lesson of 2.1.1-2.1.2: "), T("the user's Excel reported circular references (Mitigation BE2734, AI2737, the User-defined cell K196) that no check found. " +
    "Excel evaluates every argument of a LAMBDA call, even one the body uses in one branch only; LibreOffice, which runs our checks, reads lazily. " +
    "2.1.3 removes them; values unchanged.")], M + 0.25, 1.65, CW - 0.5, 1.3, { fs: 14 });
  const rules = [["1", "No cell calls a branching LAMBDA", "The builders write such a call as a plain formula. Gate: lint_branching_lambdas.py, daily and in every build."],
    ["2", "No same-year feedback without a lag", "A new link from a later block to an earlier one reads the previous year, or is a documented iteration. Reviewed in the PR."],
    ["3", "Activated workbook, every country", "check_circular_activated.py, weekly: 4 live groups, each country of the edition, FAIL on any Err:522/523."],
    ["4", "Excel smoke test at each release", "In Excel 365: activate with 4 scenarios, Ctrl+Alt+F9, no \"Circular References\" in the status bar, for each country."]];
  rules.forEach(([n, h, d], i) => {
    const x = M + i * 3.07;
    card(X, s, x, 3.25, 2.87, 3.55, H.lt2, h);
    s.addShape(X.pres.shapes.OVAL, { x: x + 0.25, y: 3.45, w: 0.6, h: 0.6, fill: { color: i < 2 ? H.accent1 : H.accent4 }, line: { color: i < 2 ? H.accent1 : H.accent4 } });
    txt(s, n, x + 0.25, 3.45, 0.6, 0.6, { fs: 20, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, h, x + 0.25, 4.15, 2.4, 0.8, { fs: 15.5, bold: true, color: H.dk2 });
    txt(s, d, x + 0.25, 4.95, 2.4, 1.8, { fs: 13 });
  });
  s.addNotes("excel_ai/core/NORMS.md section 3l. Diagnostics, not gates: core/tools/check_circular.py (Excel's static graph; its path finder " +
    "explains a loop) and check_circular_excel.py. The 2.1.1 loop: residential electricity, the producer subsidy split, the industrial price, " +
    "the BEV cost per km, BEV charging demand.");

  // ---- how we work on GitHub: the team deck of 2026-11-23, merged with CONTRIBUTING.md and RELEASING.md
  X.section("How we work on GitHub");
  s = X.dark("CPAT · TEAM GUIDE · FROM 30 NOVEMBER 2026", "How we work on GitHub",
    "The rules everyone follows, how a change gets into the model, and how releases work. The details: CONTRIBUTING.md and " +
    "RELEASING.md. In short: CONTRIBUTING_SHORT.md, in the repository. The new rules start the week of 30 November 2026.");
  s.addImage({ data: await icon(fa.FaGithub, H.accent2), x: 9.6, y: 2.0, w: 2.6, h: 2.6 });
  s.addNotes("This part is the short version of our GitHub rules. Most of you will be changing Excel-AI or working with an AI agent: " +
    "the rules are the same for both. The one-page version is CONTRIBUTING_SHORT.md; the long one, with the reasons, is CONTRIBUTING.md.");

  s = X.slide("FROM 30 NOVEMBER 2026 · THE RULES IN SHORT", "Eight rules, for people and AI agents");
  const eight = [
    ["Never push to dev or main", "Every change reaches dev through a pull request (PR)."],
    ["Work on your own branch", "Named for what it does: feature/excel-ets-floor, fix/coded-vat-rate."],
    ["Someone else approves", "The owner of the part you changed, and the checks pass, before a merge."],
    ["One topic per PR", "Small enough to review in one sitting."],
    ["Keep your branch up to date", "Merge dev into it. Never rewrite history on a shared branch."],
    ["Never force-push", "Not dev, not main, not a branch someone else works on."],
    ["AI agents follow the same rules", "A PR an agent opened is yours: read it before you ask for a review."],
    ["No stray workbooks, no private data", "Built workbooks only when worth keeping; proprietary data never leaves."],
  ];
  eight.forEach(([h, d], i) => {
    const col = Math.floor(i / 4), row = i % 4, x = M + col * 6.17, y = 1.6 + row * 1.22;
    card(X, s, x, y, 5.97, 1.08, H.lt2, "rule " + (i + 1));
    s.addShape(X.pres.shapes.OVAL, { x: x + 0.2, y: y + 0.24, w: 0.6, h: 0.6, fill: { color: [0, 2, 5].includes(i) ? H.accent1 : H.accent4 }, line: { color: [0, 2, 5].includes(i) ? H.accent1 : H.accent4 } });
    txt(s, String(i + 1), x + 0.2, y + 0.24, 0.6, 0.6, { fs: 18, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, [{ text: h, options: { bold: true, fontSize: 16, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 13.5 } }], x + 1.0, y + 0.1, 4.8, 0.92, { valign: "middle" });
  });
  txt(s, "Green: GitHub will enforce it on the paid plan (GitHub Team). Blue: kept by habit and review. Until then all eight are kept by habit.",
    M, 6.5, CW, 0.4, { fs: 12.5, italic: true, color: H.accent6 });
  s.addNotes("These are the rules for everyone. Today they are kept by habit; once we have the paid GitHub plan, GitHub itself will block a " +
    "push to dev or main and a merge without an approval. Rule 7 matters most for those of you working with Claude Code or another agent: " +
    "the PR the agent opens counts as yours.");

  s = X.slide("FROM 30 NOVEMBER 2026 · HOW A CHANGE GETS IN", "Branch, commit, pull request, review");
  const four = [["1 · BRANCH", "Start from dev", "A branch of your own: feature/, fix/, or the agent's claude/…"],
    ["2 · COMMIT", "Say what and why", "One topic per commit, starting with the part: Excel-AI: …, Coded CPAT: …"],
    ["3 · PULL REQUEST", "Into dev", "What changed and why, what you checked, what you could not check."],
    ["4 · REVIEW", "Ask the owner", "Answer every comment, then Squash and merge and delete the branch."]];
  four.forEach(([k, h, d], i) => {
    const x = M + i * 3.07;
    card(X, s, x, 1.6, 2.87, 2.75, H.lt2, k);
    txt(s, k, x + 0.25, 1.75, 2.4, 0.35, { fs: 12.5, bold: true, color: H.accent1 });
    txt(s, h, x + 0.25, 2.1, 2.4, 0.5, { fs: 19, bold: true, color: H.dk2 });
    txt(s, d, x + 0.25, 2.7, 2.4, 1.6, { fs: 14 });
    if (i < 3) s.addShape(X.pres.shapes.RIGHT_ARROW, { x: x + 2.89, y: 2.75, w: 0.16, h: 0.35, fill: { color: H.accent6 }, line: { color: H.accent6 } });
  });
  const two = [[fa.FaRobot, "With an AI agent", "It works on its own branch and opens the PR. You check what it did (a test, a run, the workbook) and say so in the PR."],
    [fa.FaFileExcel, "Workbooks and data", "Change the builder, not only the built file. Commit a built workbook only for a release. Never commit a password, key or token."]];
  for (let i = 0; i < 2; i++) {
    const [Comp, h, d] = two[i], x = M + i * 6.17;
    card(X, s, x, 4.6, 5.97, 2.2, H.dk2, h);
    s.addImage({ data: await icon(Comp, H.accent2), x: x + 0.3, y: 4.8, w: 0.55, h: 0.55 });
    txt(s, h, x + 1.05, 4.8, 4.7, 0.55, { fs: 18, bold: true, color: "FFFFFF", valign: "middle" });
    txt(s, d, x + 0.3, 5.5, 5.4, 1.25, { fs: 14.5, color: H.lt2 });
  }
  s.addNotes("The everyday loop. Reviews: within one working day, as a habit. Built workbooks are 20 to 50 MB each, and every commit of one " +
    "stays in everyone's copy forever, so build them locally and commit one only for a release. The details of a good PR and of a review " +
    "are in CONTRIBUTING.md, sections 5 and 6.");

  s = X.slide("FROM 30 NOVEMBER 2026 · HOW A CHANGE GETS IN · THE COMMANDS", "The everyday workflow, step by step");
  const flow = [["Start from dev", "git checkout dev, git pull"], ["Create a branch", "git checkout -b feature/coded-validation-ranges"],
    ["Work and commit", "Small steps; say what and why"], ["Push and open a PR", "git push -u origin <branch> (the push prints a link)"],
    ["Describe the PR", "Summary, Checks, Not checked; the records updated"], ["Checks and approval", "Fix failures with new commits on the branch"],
    ["Squash and merge", "Or turn on auto-merge (dev to main: a merge commit)"], ["Delete the branch", "GitHub offers the button"]];
  flow.forEach(([h, d], i) => {
    const x = M + (i % 4) * 3.07, y = 1.6 + Math.floor(i / 4) * 2.2;
    card(X, s, x, y, 2.87, 1.95, H.lt2, h);
    s.addShape(X.pres.shapes.OVAL, { x: x + 0.2, y: y + 0.2, w: 0.6, h: 0.6, fill: { color: H.accent1 }, line: { color: H.accent1 } });
    txt(s, String(i + 1), x + 0.2, y + 0.2, 0.6, 0.6, { fs: 20, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, h, x + 0.95, y + 0.2, 1.8, 0.6, { fs: 16, bold: true, color: H.dk2, valign: "middle" });
    txt(s, d, x + 0.2, y + 0.95, 2.5, 0.95, { fs: 13.5 });
  });
  card(X, s, M, 6.1, CW, 0.75, H.dk2, "if dev moved");
  txt(s, [{ text: "If dev moved on: ", options: { bold: true, color: H.accent2 } },
    { text: "git fetch origin, then git merge origin/dev into your branch; never rebase a pushed, shared branch.", options: { color: "FFFFFF" } }],
  M + 0.3, 6.15, CW - 0.6, 0.65, { fs: 15, valign: "middle" });
  s.addNotes("CONTRIBUTING.md section 2. Commit messages start with the part (Excel-AI: ..., Coded CPAT: ..., Data: ...), about 70 characters on the first line. " +
    "A commit that only reformats is listed in .git-blame-ignore-revs.");

  s = X.slide("FROM 30 NOVEMBER 2026 · PULL REQUESTS AND REVIEWS", "A good PR, and what a reviewer checks");
  const pr = [[fa.FaClipboardList, "A good PR", ["One topic; a title that says what it does", "Summary, Checks, Not checked",
      "The records updated: CAVEATS, TODO, CHANGELOG", "Draft PRs to show work early"]],
    [fa.FaLock, "What blocks a merge", ["No code owner's approval yet", "An approval given before your last commit",
      "A failing required check (lint today; tests once in CI)"]],
    [fa.FaSearch, "What a reviewer checks", ["It does what it says, nothing else", "Checks ran and passed; gaps are named",
      "Code follows the norms", "Workbooks: changelog, CAVEATS and check results"]]];
  for (let i = 0; i < 3; i++) {
    const [Comp, h, items] = pr[i], x = M + i * 4.1;
    card(X, s, x, 1.55, 3.9, 4.3, H.lt2, h);
    await circ(X, s, Comp, x + 0.3, 1.8, 0.75, i === 1 ? H.accent5 : H.accent1);
    txt(s, h, x + 1.2, 1.8, 2.55, 0.75, { fs: 19, bold: true, color: H.dk2, valign: "middle" });
    s.addText(bullets(items, { space: 6 }), { x: x + 0.3, y: 2.8, w: 3.35, h: 2.9, fontSize: 15, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }
  txt(s, "The owner of the part changed approves; when the author is that owner, the second owner does. Look at a review request within one " +
    "working day (a habit, not enforced). You cannot approve your own PR, nor one an agent opened in your session.", M, 6.05, CW, 0.8, { fs: 14.5 });

  s = X.slide("FROM 30 NOVEMBER 2026 · RELEASES AND WHO IS WHO", "A release when a minor version is ready, every 1-2 weeks");
  s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x: M, y: 1.6, w: 9.6, h: 0.75, rectRadius: 0.06, fill: { color: H.accent1 }, line: { color: H.accent1 } });
  txt(s, "About 12 days: work merged into dev", M, 1.6, 9.6, 0.75, { fs: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x: M + 9.75, y: 1.6, w: CW - 9.75, h: 0.75, rectRadius: 0.06, fill: { color: H.accent5 }, line: { color: H.accent5 } });
  txt(s, "2-day freeze", M + 9.75, 1.6, CW - 9.75, 0.75, { fs: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  txt(s, bullets([
    "dev is frozen 2 days before a release: only fixes for the release.",
    "The release manager merges dev into main, tags it and publishes it.",
    "main holds only the latest release: download from GitHub Releases.",
    "A fix to a released version: ask the release manager.",
  ], { space: 10 }), M, 2.7, 5.6, 3.2, { fs: 15.5 });
  table(X, s, [
    ["Part", "Main owner", "Second"],
    ["coded/, .github/", "@kcprlk", "@weronikacelniak"],
    ["data/", "@kcprlk", "@sjstretton"],
    ["excel_ai/, docs/, tools/, research/, archive/", "@sjstretton", "to be added"],
    ["The root files", "@kcprlk", "to be added"],
  ], M + 5.9, 2.7, CW - 5.9, [3.0, 1.45, CW - 5.9 - 4.45], { fs: 13.5, rowH: 0.5, boldFirst: true });
  card(X, s, M, 5.9, CW, 0.95, H.dk2, "roles");
  txt(s, [{ text: "Release manager: ", options: { bold: true, color: H.accent2 } }, { text: "Kacper Lukaszewicz (@kcprlk)", options: { color: "FFFFFF", breakLine: true } },
    { text: "Admins: ", options: { bold: true, color: H.accent2 } }, { text: "@PaulinaSchA, @AlexandraCampmas, @sjstretton, @kcprlk", options: { color: "FFFFFF" } }],
  M + 0.3, 5.97, CW - 0.6, 0.8, { fs: 15, valign: "middle" });
  s.addNotes("(Reconciled with the Excel-AI build process: a release happens when a minor version is ready, expected every 1-2 weeks.) The cycle: about twelve days of work, then two days of freeze before the release. Plan your PRs so they are merged before the freeze. " +
    "Ownership: ask the owner of the part you changed to review; when you are the owner, ask the second owner. Not sure about something? " +
    "Ask before merging: a question costs less than a revert. (.github/CODEOWNERS is the machine-readable copy; GitHub reads it on the paid plan.)");

  s = X.slide(F30 + "HOW EXCEL-AI IS BUILT AND RELEASED", "How Excel-AI is built and released");
  const bflow = [[fa.FaFileAlt, "Change document", "One document of the changes for the next development version"],
    [fa.FaMoon, "Weekly overnight build", "The new changes built overnight (e.g. Tuesday night), on a branch of dev"],
    [fa.FaBug, "Debugging", "The build is debugged on its branch"],
    [fa.FaCodeBranch, "Into dev", "Merged into dev when ready"],
    [fa.FaFlagCheckered, "Minor release to main", "When a new minor version is ready (e.g. 2.2), expected every 1-2 weeks"]];
  for (let i = 0; i < bflow.length; i++) {
    const [Comp, h, d] = bflow[i], x = M + i * 2.45;
    card(X, s, x, 1.6, 2.25, 3.0, i === 4 ? H.dk2 : H.lt2, h);
    await circ(X, s, Comp, x + 0.72, 1.8, 0.8, i === 4 ? H.accent2 : H.accent1);
    txt(s, h, x + 0.15, 2.7, 1.95, 0.6, { fs: 15.5, bold: true, color: i === 4 ? "FFFFFF" : H.dk2, align: "center" });
    txt(s, d, x + 0.15, 3.3, 1.95, 1.25, { fs: 13, align: "center", color: i === 4 ? H.lt2 : H.dk1 });
    if (i < bflow.length - 1) s.addShape(X.pres.shapes.RIGHT_ARROW, { x: x + 2.27, y: 2.9, w: 0.16, h: 0.35, fill: { color: H.accent6 }, line: { color: H.accent6 } });
  }
  const bfacts = [[fa.FaUserCog, "One build master", "Weronika (@weronikacelniak)."],
    [fa.FaFolderOpen, "Where the change document lives", "The team folder CPAT\\CPAT versions\\CPAT AI on the shared drive, not the repository."],
    [fa.FaCoins, "The builder rotates", "A build takes about USD 40 in AI credits, so the person doing the build rotates through the team: the cost is shared and no one person's setup breaks things."],
    [fa.FaPython, "Python in parallel", "Coded CPAT is developed in parallel and aligned with Excel-AI regularly."]];
  for (let i = 0; i < 4; i++) {
    const [Comp, h, d] = bfacts[i], x = M + (i % 2) * 6.17, y = 4.85 + Math.floor(i / 2) * 1.05;
    await circ(X, s, Comp, x, y + 0.08, 0.6, H.accent4);
    txt(s, [{ text: h + ": ", options: { bold: true, color: H.dk2 } }, { text: d }], x + 0.75, y, 5.2, 0.95, { fs: 13.5, valign: "middle" });
  }
  s.addNotes("The Excel-side process, from the week of 30 November 2026. A release to main still has the 2-day freeze before it (previous slide).");

  X.section("Releasing");
  s = X.slide("RELEASING.md · BRANCHES", "Branches: dev for work, main for the release");
  const box = (x, y, w, h, head, sub, fill, dark) => {
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: fill }, line: { color: fill } });
    txt(s, head, x + 0.2, y + 0.15, w - 0.4, 0.45, { fs: 18, bold: true, color: dark ? "FFFFFF" : H.dk2 });
    txt(s, sub, x + 0.2, y + 0.62, w - 0.4, h - 0.75, { fs: 13.5, color: dark ? H.lt2 : H.dk1 });
  };
  const arrow = (x1, y1, x2, y2, dash) => s.addShape(X.pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2),
    w: Math.abs(x2 - x1) || 0.001, h: Math.abs(y2 - y1) || 0.001, flipH: x2 < x1, flipV: y2 < y1,
    line: { color: H.accent6, width: 2, endArrowType: "triangle", dashType: dash || "solid" } });
  box(M, 1.7, 3.6, 1.6, "feature/  fix/  claude/", "New work and fixes, named <area>-<topic>; from dev; deleted after the merge", H.lt2, false);
  box(5.0, 1.7, 3.2, 1.6, "dev", "The shared working branch: everything merged and checked", H.accent1, true);
  box(9.15, 1.7, 3.58, 1.6, "main", "Production: the latest release and only that (GitHub's default branch)", H.dk2, true);
  box(9.15, 4.5, 3.58, 1.6, "release_2_1  ·  hotfix/", "Adjustments of 2.1, made from main at the release; a hotfix branches from it", H.lt2, false);
  box(M, 4.5, 3.6, 1.6, "user/<name>/<topic>", "A member's own work on released workbooks; never merged without a PR", H.lt2, false);
  arrow(4.2, 2.5, 5.0, 2.5); arrow(8.2, 2.5, 9.15, 2.5); arrow(10.94, 4.5, 10.94, 3.3);
  arrow(9.15, 4.9, 8.2, 3.3, "dash");
  txt(s, "PR", 4.3, 2.05, 0.6, 0.35, { fs: 14, bold: true, color: H.accent6 });
  txt(s, "release", 8.25, 2.1, 0.85, 0.35, { fs: 12, bold: true, color: H.accent6, align: "center" });
  txt(s, "merged back into dev the same day", 5.0, 3.7, 3.3, 0.6, { fs: 13.5, color: H.accent6, align: "right" });
  txt(s, "PR", 11.05, 3.7, 0.6, 0.35, { fs: 14, bold: true, color: H.accent6 });
  txt(s, "<area> is excel, coded, data, docs or app, so the branch name shows who reviews it. Until the first 2.1 release main stays as it is.",
    4.6, 4.7, 4.2, 1.5, { fs: 14 });
  s.addNotes("RELEASING.md section 1 (branches decided by the user 2026-11-20). The git helpers (SyncRepo.bat, ResetToMain.bat) still pull and push main: to change with dev.");

  s = X.slide("FROM 30 NOVEMBER 2026 · RELEASING.md · A RELEASE", "A release in four steps, when a minor version is ready");
  const rel = [["1", "Freeze", "2 days before, dev takes only fixes for the release"],
    ["2", "Check", "Weekly checks green; Coded CPAT matches Excel-AI, same Excel-AI version; both changelogs; the Excel smoke test"],
    ["3", "Promote", "A PR from dev to main; the release manager's approval is the release decision"],
    ["4", "Tag and publish", "Tag v<version> on the merge; a GitHub Release with notes and the workbooks attached"]];
  rel.forEach(([n, h, d], i) => {
    const x = M + i * 3.07;
    card(X, s, x, 1.6, 2.87, 3.55, H.lt2, h);
    s.addShape(X.pres.shapes.OVAL, { x: x + 0.25, y: 1.85, w: 0.8, h: 0.8, fill: { color: H.accent1 }, line: { color: H.accent1 } });
    txt(s, n, x + 0.25, 1.85, 0.8, 0.8, { fs: 28, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    txt(s, h, x + 0.25, 2.85, 2.4, 0.5, { fs: 20, bold: true, color: H.dk2 });
    txt(s, d, x + 0.25, 3.4, 2.4, 1.7, { fs: 14 });
  });
  card(X, s, M, 5.4, CW, 1.4, H.dk2, "versions");
  txt(s, [{ text: "Versions: ", options: { bold: true, color: H.accent2 } },
    { text: "Coded CPAT is <Excel-AI version>p<Python version>, e.g. Excel-AI 2.2.4 and Coded CPAT 2.2.4p2.26, so the two match by construction. " +
      "A Python-only release raises the p part. Cloud agent sessions cannot push tags: a person tags, or a release workflow (CI4).", options: { color: "FFFFFF" } }],
  M + 0.3, 5.5, CW - 0.6, 1.2, { fs: 15, valign: "middle" });
  s.addNotes("RELEASING.md section 2. The Excel smoke test (NORMS 3l rule 4): open excel_ai/1. Latest Cpat/MT_v<version>.xlsm, activate with 4 scenarios, " +
    "Ctrl+Alt+F9 in CPAT_v<version>_4s.xlsb, no Circular References in the status bar, for each country of the edition; the result goes in the release's PR.");

  s = X.slide("RELEASING.md · ADJUSTMENTS AND RULES", "Adjusting a release, and the rules on dev and main");
  txt(s, "An adjustment (release_2_1)", M, 1.5, 5.4, 0.5, { fs: 19, bold: true, color: H.dk2 });
  s.addText([
    "Branch from release_2_1: hotfix/2.1.0-vat-rate",
    "Fix it with a test that fails before the fix; PR into release_2_1, then release_2_1 into main",
    "Raise only what changed: Python 2.0.4p3.0 to 2.0.4p3.1; a workbook 2.0.4 to 2.0.5 (Python gets the fix too)",
    "Tag it and publish a GitHub Release",
    "Merge release_2_1 back into dev the same day",
  ].map((t, i, a) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < a.length - 1 } })),
  { x: M, y: 2.05, w: 5.4, h: 4.6, fontSize: 15, color: H.dk1, margin: 0, valign: "top", paraSpaceAfter: 10, isTextBox: true });
  table(X, s, [
    ["Role", "Who", "Does"],
    ["Admin", "four (Who is who)", "GitHub settings, rulesets, members, billing"],
    ["Area owner", "per area, CODEOWNERS", "Approves PRs that touch their area"],
    ["Release manager", "@kcprlk for now", "Runs the release; approves dev to main"],
    ["Contributor", "everyone, AI agents too", "Opens PRs; never merges their own"],
  ], 6.3, 1.55, CW - 5.7, [1.75, 2.15, CW - 5.7 - 3.9], { fs: 13.5, rowH: 0.5, boldFirst: true });
  card(X, s, 6.3, 4.25, CW - 5.7, 2.55, H.lt2, "rules");
  s.addText(bullets([
    [B("dev: "), T("PRs only; 1 approval plus code owner, stale approvals dismissed; required checks (lint, then the tests, CI1); no force-push")],
    [B("main: "), T("PRs from dev or release_2_1 only; the release manager's approval; no direct push")],
    [B("Workbooks cannot be reviewed line by line, "), T("so the required checks matter more. Rulesets need GitHub Team (paid seats).")],
  ], { space: 6 }), { x: 6.5, y: 4.4, w: CW - 6.1, h: 2.3, fontSize: 13.5, color: H.dk1, margin: 0, valign: "top", isTextBox: true });
  s.addNotes("RELEASING.md sections 3 and 4. dev must be green before the tests become required (2026-11-18: 35 Coded CPAT tests failed).");

  s = X.slide("RELEASING.md · WORKBOOKS AND SIZE", "Released workbooks, repository size and data");
  const mem = [[fa.FaFolderOpen, "Outside git", "The simplest: a copy of the released workbook in your own folder."],
    [fa.FaCodeBranch, "A user/ branch", "Each commit of a workbook adds about 50 MB for everyone, forever: fine for a few commits."],
    [fa.FaArrowCircleRight, "Bringing a change in", "A PR to dev or an issue; the builder's owner makes it in the source."]];
  for (let i = 0; i < mem.length; i++) {
    const [Comp, h, d] = mem[i], y = 1.6 + i * 1.15;
    await circ(X, s, Comp, M, y, 0.75);
    txt(s, [{ text: h, options: { bold: true, fontSize: 16, color: H.dk2, breakLine: true } }, { text: d, options: { fontSize: 13.5 } }], M + 0.95, y - 0.05, 4.9, 1.05);
  }
  [["2.5 GB", "history (2026-11-18)"], ["2.1 GB", "of it workbooks"], ["+50 MB", "each Excel-AI release"]].forEach(([n, l], i) => {
    const x = 6.5 + i * 2.13;
    card(X, s, x, 1.6, 2.0, 1.3, H.lt2, n);
    txt(s, n, x + 0.15, 1.68, 1.75, 0.6, { fs: 26, bold: true, color: H.accent1 });
    txt(s, l, x + 0.15, 2.3, 1.75, 0.5, { fs: 13 });
  });
  txt(s, bullets(["Release workbooks to GitHub Releases, not into git", "Generated files built in CI or at the release",
    "Checks without committed workbooks; Git LFS only where needed", "Optional, once: remove old workbooks from the history"], { space: 4 }),
  6.5, 3.1, 6.2, 1.7, { fs: 13.5 });
  card(X, s, M, 5.15, CW, 1.65, H.dk2, "data");
  txt(s, [{ text: "Data: ", options: { bold: true, color: H.accent2 } },
    { text: "since 2026-11-17 the repository holds the full dataset with the six proprietary tables, so every member and clone has them. " +
      "Decide who may see them before the team grows; a separate private data repository is the usual answer (proprietary editions will move outside).",
    options: { color: "FFFFFF" } }], M + 0.3, 5.25, CW - 0.6, 1.45, { fs: 15, valign: "middle" });
  s.addNotes("RELEASING.md sections 5-7; size work deferred to right after the next release (coded/TODO.md CI10, CI11). " +
    "Each releases/ folder already keeps the newest release only (2.1), and the website is built in CI.");

  s = X.slide("FROM 30 NOVEMBER 2026 · CONTRIBUTING.md · ENFORCED OR HABIT", "What GitHub will enforce, and what we keep by habit");
  const enf = [["No push to dev or main; changes only through PRs", "GitHub (ruleset)"],
    ["A code owner's approval; stale approvals dismissed", "GitHub (ruleset, CODEOWNERS)"], ["Checks pass before a merge", "GitHub (required status checks)"],
    ["No force-push or deletion of dev and main", "GitHub (ruleset)"], ["You cannot approve your own PR", "GitHub"],
    ["Branch names, one topic per PR, messages, description, records", "Us (review)"],
    ["Built workbooks only when worth keeping; no data that may not be shared", "Us (review)"]];
  s.addTable([[{ text: "Rule", options: { bold: true, color: "FFFFFF", fill: { color: H.dk2 } } }, { text: "Enforced by", options: { bold: true, color: "FFFFFF", fill: { color: H.dk2 } } }]]
    .concat(enf.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: j === 1, color: j === 1 ? (r[1].startsWith("Us") ? H.accent4 : H.accent1) : H.dk1,
      fill: { color: i % 2 ? "FFFFFF" : H.lt2 } } })))),
  { x: M, y: 1.55, w: CW, colW: [8.333, 3.8], fontSize: 15, rowH: 0.5, valign: "middle", border: { type: "none" }, margin: [0, 0.12, 0, 0.12] });
  txt(s, "Today: GitHub's Free plan, so all of it is kept by habit; with GitHub Team, the rulesets of the appendix of CONTRIBUTING.md " +
    "(1 approval, code owner review, conversation resolution, the lint check; up-to-date branches off until the tests run in CI; squash and merge commits, not rebase).",
  M, 5.75, CW, 1.0, { fs: 14.5 });

  s = X.slide("CONTRIBUTING.md · DECISIONS", "Decided, and still to decide");
  const dd = [[fa.FaCheckCircle, H.accent1, "Decided (19 and 23 November)", ["Approval by the part's owner; two owners per part",
      "Squash into dev; merge commits between dev and main", "Write access for every member", "Up-to-date branches not required until tests run in CI",
      "Review within one working day, as a habit", "Built workbooks stay in git for now, only when worth keeping",
      "Owners, release manager and admins: Who is who, CODEOWNERS"]],
    [fa.FaHourglassHalf, H.accent5, "To decide before the rules apply", ["The second owners of excel_ai/, research/, tools/, docs/, archive/ and the root files",
      "One approval or two for some parts", "How workbooks are stored later (Git LFS or GitHub Releases)", "Who may see the full data", "The GitHub Team plan"]]];
  for (let i = 0; i < 2; i++) {
    const [Comp, col, h, items] = dd[i], x = M + i * 6.17;
    card(X, s, x, 1.55, 5.97, 5.2, H.lt2, h);
    await circ(X, s, Comp, x + 0.3, 1.8, 0.75, col);
    txt(s, h, x + 1.25, 1.8, 4.5, 0.75, { fs: 19, bold: true, color: H.dk2, valign: "middle" });
    s.addText(bullets(items, { space: 6 }), { x: x + 0.3, y: 2.8, w: 5.4, h: 3.85, fontSize: 15, color: H.dk1, valign: "top", margin: 0, isTextBox: true });
  }

  X.section("Example prompts");
  s = X.slide("EXAMPLE PROMPTS", "Ask about the model");
  const p1 = ["Explain how the retail price of diesel is built up, with the cells in the mitigation workbook.",
    "Which legacy bugs affect revenue? Show the CPAT 1.0 formula and ours side by side.",
    "Where does the Distribution module get its fuel price changes from?",
    "What changed between 2.2.4 and 2.2.5? Read CHANGELOG.md and CAVEATS.md.",
    "Is this difference from CPAT 1.0 a bug or an issue? Register it.",
    "What does the code egy.mit.co2.tot.tot.2 mean? Use the codes map."];
  for (let i = 0; i < p1.length; i++) {
    const col = i % 2, row = Math.floor(i / 2), x = M + col * 6.15, y = 1.65 + row * 1.6;
    card(X, s, x, y, 5.95, 1.4, H.lt2, "prompt");
    await circ(X, s, fa.FaComments, x + 0.2, y + 0.4, 0.6, col ? H.accent4 : H.accent1);
    txt(s, "\u201C" + p1[i] + "\u201D", x + 1.0, y + 0.1, 4.8, 1.2, { fs: 14.5, italic: true, valign: "middle" });
  }

  s = X.slide("EXAMPLE PROMPTS", "Ask it to change something, then check");
  const p2 = [["Change", "Add a chart of revenue by fuel to the Macro-Fiscal Diagnostic, as the Overview's. Follow NORMS.md. Do not change anything else."],
    ["Fix", "The household chart is empty for Senegal. Find out why, fix it, run the daily checks and log it in CAVEATS.md."],
    ["Python", "Make Coded CPAT replicate Excel-AI 2.2.5, then run the tests and compare with the Excel workbook."],
    ["Release", "Build the next release of Mitigation and the unified CPAT, run the weekly checks, and tell me what changed."],
    ["Save", "Commit to your own branch, push it and open a PR into dev with Summary, Checks and Not checked."]];
  p2.forEach(([t, p], i) => {
    const y = 1.6 + i * 1.0;
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x: M, y, w: 1.6, h: 0.8, rectRadius: 0.08, fill: { color: H.accent1 }, line: { color: H.accent1 } });
    txt(s, t, M, y, 1.6, 0.8, { fs: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    card(X, s, M + 1.8, y, CW - 1.8, 0.8, H.lt2, "prompt " + t);
    txt(s, "\u201C" + p + "\u201D", M + 2.0, y, CW - 2.2, 0.8, { fs: 14, italic: true, valign: "middle" });
  });
  txt(s, "Tips: one task per prompt; say what not to change; ask for the checks the change needs; read the diff before you keep it.",
    M, 6.55, CW, 0.4, { fs: 13, italic: true, color: H.accent6 });

  X.section("More");
  otherDecks(X, 3);
  s = X.dark("IN SHORT", "A branch, a PR into dev, a review", "Everything else (rules, logs, codes) the AI already reads from the repository.");
  darkList(X, s, ["From 30 Nov: start from dev, your own branch", "Copilot: Current checkout; Claude Code: its PR is yours",
    "Checks: daily and weekly; no branching LAMBDA in a cell", "Someone else approves; squash and merge",
    "Bugs fixed, issues kept; log every task"], { fs: 15 });

  return X.write("03_CPAT-AI_Developing_latest.pptx");
}

// =====================================================================================
// DECK 4: CPAT-AI Python (Coded CPAT), all in one
// =====================================================================================
async function deckPython() {
  const X = newDeck("CPAT-AI Python: Coded CPAT", "CPAT-AI Python (Coded CPAT)  ·  WB CPAT Team  ·  " + DATE + "  ·  Screens: public data");
  let s;

  X.section("Why");
  s = X.dark("04 · CPAT-AI PYTHON · CODED CPAT 2.2.x · FOR ANALYSTS WHO CODE", "The CPAT model in Python, number for number",
    "The twin of CPAT-AI Excel: the same data, inputs, codes and equations, written to be read, tested on every change, fast enough for many countries.");
  [["1e-9", "agreement with the Excel workbooks"], ["372", "tests in the suite"], ["~1 s", "one country, two scenarios"]].forEach(([v, l], i) => {
    const y = 1.3 + i * 1.7;
    txt(s, v, 8.2, y, 4.5, 0.9, { fs: 54, bold: true, color: H.accent2 });
    txt(s, l, 8.2, y + 0.9, 4.5, 0.5, { fs: 16, color: "FFFFFF" });
  });

  await cardsSlide(X, "IN ONE SLIDE", "One model, two forms, the same numbers", [
    ["Exact", ["Every output code of the Excel-AI release, both scenario groups, 2022-2041, within 1e-9"], fa.FaCheckCircle, H.accent1],
    ["Fast", ["One country and two scenarios in about a second; reruns compute only what changed"], fa.FaBolt, H.accent4],
    ["Readable", ["One small function per equation, named with the Excel codes; a documentation book"], fa.FaEye, H.accent5],
    ["Honest", ["Bugs are never copied: the replication found and fixed them in both models"], fa.FaShieldAlt, H.dk2],
  ]);

  s = X.slide("WHAT IT IS", "Excel-AI is the specification; Python is its twin");
  [["CPAT-AI Excel", "the unified workbook: readable cells", H.accent1], ["Coded CPAT", "the same rows, codes and equations in Python", H.accent4],
    ["Ways in", "command line, Python, the Shiny app", H.dk2]].forEach(([t, d, col], i) => {
    const x = M + i * 4.1;
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.7, w: 3.6, h: 1.4, rectRadius: 0.08, fill: { color: col }, line: { color: col } });
    txt(s, [{ text: t, options: { bold: true, fontSize: 20, color: "FFFFFF", breakLine: true } }, { text: d, options: { fontSize: 13.5, color: "FFFFFF" } }],
      x + 0.2, 1.7, 3.2, 1.4, { valign: "middle" });
    if (i < 2) s.addShape(X.pres.shapes.LINE, { x: x + 3.65, y: 2.4, w: 0.4, h: 0, line: { color: H.accent6, width: 2, endArrowType: "triangle" } });
  });
  txt(s, bullets([
    [B("What it computes: "), T("energy prices, power, fuel use, emissions, revenues, GDP effects, welfare and efficient prices for 2022-2041; households by decile; air pollution deaths and welfare; transport co-benefits")],
    [B("How it stays equal: "), T("every Excel row has an output code (e.g. egy.mit.co2.tot.tot.2). The tests compare Python with the workbooks code by code and year by year; a block is done only when all its codes match.")],
    [B("Why have both: "), T("Excel for people to read and check; Python for speed, many countries, testing and apps. Each checks the other.")],
  ], { space: 10 }), M, 3.5, CW, 3.2, { fs: 15 });

  X.section("What is new");
  await cardsSlide(X, "WHAT IS NEW", "Coded CPAT 2.2.x replicates each CPAT-AI 2.2 release", [
    ["Every module", ["Mitigation, Distribution, Air pollution and Transport co-benefits of the same Excel-AI release (2.2.4p2.26: Excel-AI 2.2.4)"], fa.FaLayerGroup, H.accent1],
    ["Every instrument", ["The CBAM products as fuel use in tool mode, the ETS and feebates by sector, the measures, the emissions calibration switch"], fa.FaCog, H.accent4],
    ["Every country", ["The air pollution and transport co-benefits of every country, the store the Excel workbooks read"], fa.FaDatabase, H.accent5],
    ["Online", ["The app can be built as a Shinylive site (coded/deploy/make_shinylive.py), on a public edition only (Default or Open)"], fa.FaPython, H.dk2],
  ], [B("Version naming: "), T("<Excel-AI version>p<Python version>: 2.2.4p2.26 is Python version 2.26 of the replication of Excel-AI 2.2.4; the 2.2.5 replication follows the 2.2.5 build.")]);

  statsSlide(X, "STATUS", "Every number checked against the workbooks", [
    ["372", "tests in the suite (browser tests included; coded/cpat_testing/)"],
    ["18,700+", "output codes compared with Excel at release 2.0.3, every reference scenario"],
    ["81 of 81", "checks of the tests by policy: Excel = Python (2.0.3)"],
    ["1e-9", "tolerance: relative above 1, absolute below"],
    ["0", "known differences with Excel-AI 2.2.2 (M29 fixed in both; coded/CHANGELOG.md)"],
    ["5", "modules: mitigation, distribution, air pollution, transport co-benefits, settings runs"],
  ], "Sources: coded/CHANGELOG.md, coded/CAVEATS.md and coded/README.md.");

  X.section("How it works");
  s = X.slide("HOW A RUN WORKS", "Baseline first, then each scenario");
  const flow = ["Scenario set", "Prepare", "Year loop", "Finish", "Modules", "Results"];
  const fd = ["inputs by name, baseline first", "all years: prices, policies, costs", "2022-2041: power, fuel use, emissions, GDP", "all-year rows (NDC)", "distribution, air pollution, transport", "by output code"];
  flow.forEach((t, i) => {
    const w = 1.85, x = M + i * 2.03;
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.8, w, h: 1.6, rectRadius: 0.08, fill: { color: i === 2 ? H.accent1 : H.lt2 }, line: { color: i === 2 ? H.accent1 : H.lt2 } });
    txt(s, [{ text: t, options: { bold: true, fontSize: 15, color: i === 2 ? "FFFFFF" : H.dk2, breakLine: true } }, { text: fd[i], options: { fontSize: 12.5, color: i === 2 ? "FFFFFF" : H.dk1 } }],
      x + 0.12, 1.8, w - 0.24, 1.6, { valign: "middle" });
  });
  txt(s, bullets([
    [B("One order: "), T("cpat_model/mitigation/chain.py is the only place the order of the blocks is written, as the Mitigation sheet")],
    [B("One context: "), T("each block is block(run) or year_block(run, t); Run holds state, data, inputs, settings and the baseline; a year view Y reads and writes rows")],
    [B("Cached: "), T("the baseline, the data steps and every scenario already run, so a rerun computes only what changed")],
    [B("Modules after Mitigation: "), T("air pollution and transport co-benefits run after it and feed their rows back, as the unified workbook links them")],
  ], { space: 9 }), M, 3.85, CW, 2.95, { fs: 15 });

  s = X.slide("SPEED", "From five seconds to under one");
  s.addChart(X.pres.charts.BAR, [{ name: "Seconds", labels: ["Before (two scenarios)", "Baseline cached", "Unchanged rerun"], values: [5.3, 0.8, 0.05] }], {
    x: M, y: 1.6, w: 7.2, h: 4.9, barDir: "bar", chartColors: [H.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 14, dataLabelFormatCode: "0.0#",
    dataLabelColor: H.dk1, catAxisLabelColor: H.dk1, valAxisLabelColor: H.accent6, catAxisLabelFontSize: 14, valAxisLabelFontSize: 12,
    valGridLine: { color: "D5DDD8", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false, showTitle: true, title: "Seconds, Egypt, two scenarios",
    titleFontSize: 14, titleColor: H.dk2, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", titleFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", catAxisOrientation: "maxMin" });
  txt(s, bullets([
    [B("Target: "), T("one country and two scenarios in under a second. Met with the baseline and data cached.")],
    [B("Checked by a test: "), T("test_speed.py: a cached run equals a fresh one exactly, and is fast")],
    [B("Many countries: "), T("cpat-run --countries A B runs them together; each equals its run alone within 1e-9")],
  ], { space: 10 }), 8.2, 1.8, 4.55, 4.7, { fs: 15 });

  await cardsSlide(X, "THE DATA", "The same data as Excel, as tidy tables", [
    ["Tidy CSV", ["One table per file, keys first (country, year, codes), then the value", "Converted to Excel's layout and back, exactly"], fa.FaDatabase, H.accent1],
    ["Editions", ["Main (default, every country), EMM, the public Default and Open in data/", "data/editions.csv lists them; CPAT_DATA_DIR points elsewhere"], fa.FaLayerGroup, H.accent4],
    ["The rule", ["Results from real data stay inside", "The deployed Shiny app and anything shared use a public edition"], fa.FaShieldAlt, H.accent5],
  ]);

  s = X.slide("THE CODE", "Where everything is in coded/");
  const tree = [["cpat_model/core/", "index sets, the variable registry (every Excel row and its code), the run loop and cache, Run and YearRows"],
    ["cpat_model/mitigation/", "one folder per block of the Mitigation sheet (13): block.py, equations.py, data.py; chain.py gives the order"],
    ["cpat_model/distribution/", "the Distribution sheet: households by decile"],
    ["cpat_model/air_pollution/", "concentrations, health burden, valuation, unit damages"],
    ["cpat_model/transport_cobenefits/", "accidents, congestion, road damage"],
    ["cpat_model/results/", "Results: by_code, distribution_by_code, tcb_by_code, air_by_code; stored results"],
    ["cpat_shiny/, app.py", "the Shiny app"],
    ["cpat_testing/", "the pytest suite and the Excel reference values"],
    ["cpat_documentation/", "spec and plan, the equation list, the app's texts"]];
  s.addTable(tree.map(([a, b], i) => [{ text: a, options: { fontFace: "Courier New", bold: true, fontSize: 13, color: H.dk2, fill: { color: i % 2 ? H.lt1 : H.lt2 } } },
    { text: b, options: { fontSize: 13.5, color: H.dk1, fill: { color: i % 2 ? H.lt1 : H.lt2 } } }]),
  { x: M, y: 1.6, w: CW, colW: [4.2, 7.93], border: { type: "solid", pt: 0.5, color: "D5DDD8" }, valign: "middle", margin: [3, 6, 3, 6], rowH: 0.5 });

  await cardsSlide(X, "READABLE FIRST", "One equation, one function, Excel's names", [
    ["The equation list", ["cpat_documentation/equations/: every equation (Equations.qmd), generated from equations.yaml", "Each with its function"], fa.FaBook, H.accent1],
    ["Excel's codes", ["Variables carry the Excel-AI codes and input names (CPLevelTarget, ...)", "The codes map is shared"], fa.FaEye, H.accent4],
    ["Norms", ["coded/NORMS.md: Google-style docstrings (ruff D417), one name one meaning, PEP 8 at 120 characters", "ruff and mypy on every push"], fa.FaCheckCircle, H.accent5],
  ]);

  X.section("Testing");
  s = X.slide("TESTING", "Every block against the workbooks");
  txt(s, bullets([
    [B("Mitigation: "), T("every output code, Egypt, scenarios 1-2, 2022-2041; also the engineer road model and the new instruments switched on")],
    [B("Distribution: "), T("every code, basket and ten deciles")],
    [B("Air pollution: "), T("every row of the AirPollution tab")],
    [B("Transport co-benefits: "), T("modes Legacy and Engineer, both scenario groups")],
    [B("By policy and preset: "), T("each policy alone against the baseline; the pre-defined scenarios")],
    [B("Several countries, the package, speed, data: "), T("test_multi_country, test_package, test_speed, the data tests")],
  ], { space: 9 }), M, 1.7, 7.3, 5.0, { fs: 15 });
  card(X, s, 8.3, 1.7, 4.43, 4.6, H.dk2, "run tests");
  txt(s, [{ text: "Run them", options: { bold: true, fontSize: 20, color: "FFFFFF", breakLine: true } }, { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "cd coded", options: { fontFace: "Courier New", fontSize: 15, color: H.accent2, breakLine: true } },
    { text: "pytest", options: { fontFace: "Courier New", fontSize: 15, color: H.accent2, breakLine: true } }, { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "About a minute, before every commit; also in the daily tier of run_checks.py. The references are re-extracted from the workbooks at each Excel release.", options: { fontSize: 14, color: H.lt2 } }],
  8.6, 1.9, 3.9, 4.2);

  tableSlide(X, "BUGS FOUND BY WRITING IT TWICE", "The replication found bugs in both models", [
    ["Bug", "What", "Status"],
    ["M15", "VAT on efficient prices at the 2022 rate in every year", "Fixed in Excel and Python"],
    ["M16", "Freight BEV feebate at the ICEV truck's distance", "Fixed"],
    ["M17", "Plug-in hybrid cost mixed two price bases", "Fixed"],
    ["M19", "Nominal GDP divided by a billion twice", "Fixed"],
    ["M20", "LNG and European gas prices swapped", "Fixed"],
    ["M21", "Methane fee: division by zero", "Fixed"],
    ["M22", "Distribution: a % added to amounts in LCU", "Fixed"],
    ["CB1-CB3", "Python's own: several countries in one call; methane inventory year; a sum over a set", "Fixed (2.2)"],
    ["CB4", "An input of 1 not read as true", "Fixed (2.0.5p2.3)"],
  ], [1.4, 7.73, 3.0], "The rule is the same as Excel: bugs are never copied; issues are replicated and tracked.", { fs: 14, rowH: 0.46 });

  X.section("Using it");
  await cardsSlide(X, "USING IT", "Three ways into the same model", [
    ["The app", ["Double-click coded/Run_CPAT_App.bat", "Tabs: User-defined scenario, Scenarios and run, Data, Dashboard, Results"], fa.FaLaptopCode, H.accent1],
    ["The command line", ["python run_model.py", "cpat-run --countries EGY MAR --scenarios 1 2"], fa.FaTerminal, H.accent4],
    ["From Python", ["import cpat_model; cpat_model.run(...)", "results by output code"], fa.FaPython, H.accent5],
  ], [B("Documentation: "), T("the website's CPAT Python tab (cpmodelai.github.io/docs) and coded/README.md.")]);

  s = X.slide("USING IT · COMMAND LINE AND PYTHON", "A few lines to a result");
  const code1 = ["conda env create -f environment.yml", "conda activate cpat_p", "python run_model.py", "python run_model.py my_set.csv --scenarios 1 2 --xlsx", "cpat-run --countries EGY MAR --settings-runs", "pytest"];
  const code2 = ["import cpat_model", "from cpat_model.inputs import read_scenario_set", "results = cpat_model.run(read_scenario_set())", "results.by_code('EGY').loc['egy.mit.co2.tot.tot.2']", "results.distribution_by_code('EGY')", "results.tcb_by_code('EGY')"];
  [[code1, "Command line (from coded/)"], [code2, "From Python"]].forEach(([lines, t], i) => {
    const x = M + i * 6.15;
    txt(s, t, x, 1.6, 5.95, 0.4, { fs: 16, bold: true, color: H.dk2 });
    s.addShape(X.pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 5.95, h: 3.4, rectRadius: 0.06, fill: { color: H.dk2 }, line: { color: H.dk2 } });
    s.addText(lines.map((l, j) => ({ text: l, options: { breakLine: j < lines.length - 1 } })), { x: x + 0.25, y: 2.25, w: 5.5, h: 3.1, fontFace: "Courier New", fontSize: 12, color: "FFFFFF", valign: "top", margin: 0, paraSpaceAfter: 6, isTextBox: true });
  });
  txt(s, "Results come by output code and year: the same codes as the Excel workbook and the codes map.", M, 5.8, CW, 0.5, { fs: 14, italic: true, color: H.accent6 });

  picSlide(X, "USING IT · THE APP", "The Shiny app: the User-defined page, generated from Excel",
    "app_userdefined.png", 1400, 1000, "The User-defined scenario tab of the Shiny app", "Tab User-defined scenario (public data); " + ILL, [
      [B("Start: "), T("double-click coded/Run_CPAT_App.bat, or shiny run app.py")],
      [B("Same page as Excel: "), T("its controls are generated from the Excel page specification (sections Scenario, A-F), so the two never drift")],
      [B("Then: "), T("add the scenario to the set, run on Scenarios and run")],
      [B("Tabs: "), T("User-defined scenario, Scenarios and run (with settings runs), Data, Dashboard, Results")],
    ]);
  picSlide(X, "USING IT · THE APP", "The app's Dashboard and Results",
    "app_dashboard.png", 1400, 1100, "The Dashboard tab of the Shiny app", "Tab Dashboard (public data); " + ILL, [
      [B("Key results: "), T("carbon price, effective carbon price, CO2, revenue, GDP, road deaths averted")],
      [B("Charts: "), T("carbon price, CO2, revenue, GDP, energy prices, households by decile, transport co-benefits")],
      [B("Results: "), T("every output code, downloadable as CSV or a workbook")],
      [B("Several countries "), T("in one run")],
    ]);
  await cardsSlide(X, "USING IT · AS A PACKAGE", "Install it anywhere, bring your own data", [
    ["Install", ["pip install from GitHub (subdirectory coded); cpat[app] for the app", "Needs read access to the repository"], fa.FaBox, H.accent1],
    ["Point at data", ["Set CPAT_DATA_DIR to a folder laid out as data/", "The package holds no data"], fa.FaDatabase, H.accent4],
    ["Run", ["cpat-run --scenarios 1 2 --out results/", "Version <Excel>.<Python>, e.g. 2.0.6.2.5"], fa.FaTerminal, H.accent5],
  ]);

  X.section("Design questions");
  s = X.slide("coded/DESIGN_QUESTIONS.md", "Design questions: evidence and a leaning, decided together");
  const dsteps = [[fa.FaSearch, "Seen", "What was found in the code, and where, often measured (counts, timings)"],
    [fa.FaBalanceScale, "Options", "Two to six ways forward, each with what it gains and what it costs"],
    [fa.FaCompass, "Leaning", "The current preference: a suggestion to discuss, not a decision"],
    [fa.FaGavel, "Decided", "The rule goes into NORMS.md, the work into TODO.md, a log entry into CAVEATS.md"]];
  for (let i = 0; i < 4; i++) {
    const [Comp, h, b] = dsteps[i], x = M + i * 3.07;
    card(X, s, x, 1.6, 2.87, 3.6, H.lt2, h);
    await circ(X, s, Comp, x + 0.25, 1.85, 0.8, i === 3 ? H.accent4 : H.accent1);
    txt(s, h, x + 0.25, 2.85, 2.4, 0.5, { fs: 20, bold: true, color: H.dk2 });
    txt(s, b, x + 0.25, 3.4, 2.4, 1.7, { fs: 14.5 });
  }
  txt(s, "Problems and ideas found while reading the Python code, collected so the team decides them together, at a rebuild or a planned restructuring. " +
    "Ids Q1-Q13; a decided question is marked Decided with a pointer, and removed at the next clean-up.", M, 5.5, CW, 0.9, { fs: 15 });

  s = X.slide("DESIGN QUESTIONS", "The 13 questions and where each stands");
  const hdr = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: H.dk2 } } });
  const Q = [["Q1", "Blocks as functions or as classes?", "Open: for the team"],
    ["Q2", "Block arguments a block does not use", "Done: a Run context (62 unused to 1)"],
    ["Q3", "Equations written inline in the blocks", "Decided A: mitigation done; distribution left"],
    ["Q4", "Folder structure of mitigation/", "Done: a folder per block (13)"],
    ["Q5", "NumPy rows in the blocks, labelled arrays in the norm", "Leaning: the norm describes NumPy inside blocks"],
    ["Q6", "Working values in state under _ keys, undeclared", "Leaning B: typed structures; _fuel done"],
    ["Q7", "Loops over countries in model code", "Leaning: survey first"],
    ["Q8", "Docstrings; the common short names", "Decided: Google style; norm in, blocks left"],
    ["Q9", "Codes as named constants instead of strings", "Leaning: shared families, local constants"],
    ["Q10", "Comments in block functions", "Decided: the draft norm, with Q8"],
    ["Q11", "Helper lambdas at and ref, or a year view", "Done: YearRows (Y.at, Y.prev, Y.ref, Y.set)"],
    ["Q12", "Where Coded-only quantities live; who reviews them", "Open: for the builder of steps 1.1-1.4"],
    ["Q13", "One style of row access (road.py)", "Done: road reads through YearRows"]];
  s.addTable([[hdr("Id"), hdr("Question"), hdr("Where it stands")]].concat(Q.map((r, i) => r.map((c, j) => ({ text: c,
    options: { bold: j === 0, color: j === 0 ? H.accent1 : (j === 2 && /^Done|^Decided/.test(c) ? H.accent4 : H.dk1), fill: { color: i % 2 ? "FFFFFF" : H.lt2 } } })))),
  { x: M, y: 1.45, w: CW, colW: [0.8, 5.9, 5.433], fontSize: 13, rowH: 0.385, valign: "middle", border: { type: "none" }, margin: [0, 0.1, 0, 0.1] });
  s.addNotes("The table of coded/DESIGN_QUESTIONS.md with each question's leaning or decision shortened (as of 2026-11-24). Blue: decided or done.");

  s = X.slide("DESIGN QUESTIONS · STRUCTURE", "Structure: how the blocks are built and connected");
  const st = [["Q1 · Functions or classes", "The blocks are plain functions sharing one store of rows (state), in the order of chain.py. Classes would be allowed if equations stay plain functions.", "Leaning: none yet (for the team)"],
    ["Q2 · Unused block arguments", "Every block took (state, db, inputs, settings, baseline): 62 unused arguments. Now one frozen Run per scenario; the 35 blocks take run.", "Done (2026-11-22): option C"],
    ["Q4 · Folder structure", "mitigation/ was 22 flat files; with an equations file per block it would have been about 35. Now one folder per block (13), the same file names in each.", "Done (2026-11-22): option A"],
    ["Q6 · Undeclared working values", "About 15 _ keys (_power, _fuel, _year, ...) pass data between blocks; no list said who writes and who reads each.", "Leaning B: typed structures; _fuel done"]];
  st.forEach(([h, b, l], i) => {
    const x = M + (i % 2) * 6.17, y = 1.55 + Math.floor(i / 2) * 2.7;
    card(X, s, x, y, 5.97, 2.5, H.lt2, h);
    txt(s, h, x + 0.3, y + 0.2, 5.4, 0.45, { fs: 19, bold: true, color: H.dk2 });
    txt(s, b, x + 0.3, y + 0.7, 5.4, 1.25, { fs: 14 });
    txt(s, l, x + 0.3, y + 1.95, 5.4, 0.4, { fs: 14, bold: true, color: H.accent1 });
  });

  s = X.slide("DESIGN QUESTIONS · READABILITY", "Readability: equations, docstrings, comments, one style");
  const rd = [[fa.FaSquareRootAlt, "Q3 · Equations", "Decided A: each block's equations in its equations.py as pure functions (policies: 31). Every mitigation block done; distribution left."],
    [fa.FaFileAlt, "Q8 · Docstrings", "Decided: Google style. An equation's docstring: id, equation, Years, Args, Returns, Excel-AI rows; the block's: Reads, Writes. ruff D417; a test checks each Writes list."],
    [fa.FaCommentDots, "Q10 · Comments", "Decided: no comments on obvious lines; the block docstring says its stage, what it reads and writes; short section markers inside."],
    [fa.FaRoute, "Q13 · One style", "Done: road.py reads and writes through YearRows like every other block (550 calls), byte-identical outputs."]];
  for (let i = 0; i < 4; i++) {
    const [Comp, h, b] = rd[i], x = M + i * 3.07;
    await circ(X, s, Comp, x, 1.6, 0.85, i === 3 ? H.accent4 : H.accent1);
    txt(s, h, x, 2.65, 2.87, 0.5, { fs: 18, bold: true, color: H.dk2 });
    txt(s, b, x, 3.2, 2.87, 2.9, { fs: 14 });
  }
  txt(s, "Left: the docstrings of the blocks (TODO N12), and Q3's equations in distribution.", M, 6.2, CW, 0.5, { fs: 15, bold: true, color: H.accent1 });

  s = X.slide("DESIGN QUESTIONS · MEASURED", "Speed, loops and codes: what was measured");
  const ms = [["500×", "Q5 · xarray is about 500 times slower than NumPy for one row (902 µs against 1.8 µs; pandas 236 µs), so the blocks stay on NumPy"],
    ["62–117", "Q7 · loops over countries, mostly in the data steps (run once and cached); those in the year loop cost speed"],
    ["82%", "Q9 · of the 548 codes the code writes appear in one file only, so codes can be local constants with shared families"],
    ["1,024", "Q11 · calls through the year view Y after the 22 at/ref/put lambdas were removed (done)"]];
  ms.forEach(([n, l], i) => {
    const x = M + i * 3.07;
    card(X, s, x, 1.6, 2.87, 3.9, H.lt2, n);
    txt(s, n, x + 0.2, 1.85, 2.47, 1.0, { fs: 38, bold: true, color: H.accent1 });
    txt(s, l, x + 0.2, 2.95, 2.47, 2.45, { fs: 14 });
  });
  txt(s, "Target: one country with two scenarios in under 1 second (about 0.8 s with data and baseline cached).", M, 5.8, CW, 0.6, { fs: 16 });
  s.addNotes("Q5 timings: one row of 1 country x 20 years, a * b + a / (b + 1), measured 2026-11-18. Q7 counts 2026-11-17 (62) and after Excel-AI 2.0.2 " +
    "(117, broad search). Q9 measured 2026-11-19: 548 distinct codes, 451 in one file, 278 used once. Q11 done 2026-11-22.");

  s = X.slide("DESIGN QUESTIONS · Q12", "Q12 · Where do quantities Excel-AI does not have belong?");
  card(X, s, M, 1.5, CW, 1.75, H.lt2, "plan");
  txt(s, [B("The plan: "), T("Coded-only quantities go in a separate cpat_model/extended/, read the finished results, never feed back, and are flagged engine = coded. "),
    B("Today: "), T("extended/ does not exist; the Coded-only rows gdp_yr, gdp_yrc and gva sit in the replicated blocks gdp and totals. The every-code test still passes, " +
      "and an Excel-AI TODO plans to add these rows to Excel-AI: perhaps an unrecorded change of plan.")], M + 0.3, 1.6, CW - 0.6, 1.55, { fs: 14.5, valign: "middle" });
  [["A · Keep the rule", "Move the Coded-only rows into extended/, reading the finished state; write the rule into NORMS 0.1. Keeps \"Excel-AI is the specification\" visibly true."],
    ["B · Allow them in the blocks", "When Excel-AI is to adopt a row, it may live in the block, flagged engine = coded until it does; the norm says who decides which kind a new quantity is."]].forEach(([h, b], i) => {
    const x = M + i * 6.17;
    card(X, s, x, 3.5, 5.97, 2.2, H.lt2, h);
    txt(s, h, x + 0.3, 3.7, 5.4, 0.45, { fs: 19, bold: true, color: H.dk2 });
    txt(s, b, x + 0.3, 4.2, 5.4, 1.4, { fs: 14.5 });
  });
  txt(s, "Either way: who reviews the method of a Coded-only quantity, which has no Excel-AI to be checked against? Leaning: none yet.",
    M, 5.95, CW, 0.6, { fs: 16, bold: true, color: H.accent1 });
  s.addNotes("coded/DESIGN_QUESTIONS.md Q12 (added 2026-11-20). 726 rows of stored_indicators.csv are engine = coded. A question for the colleague who built steps 1.1-1.4.");

  s = X.slide("DESIGN QUESTIONS", "Done, cheap to do next, and for the team");
  const cols = [[fa.FaCheckCircle, H.accent1, "Done or decided", ["Q2: a Run context", "Q4: a folder per block", "Q11, Q13: the year view YearRows everywhere",
      "Q3: equations as pure functions (mitigation)", "Q8, Q10: Google-style docstrings, the comment norm"]],
    [fa.FaBolt, H.accent4, "Next, step by step", ["Q8: the docstrings of the blocks (N12)", "Q3: the equations of distribution", "Q6: the other _ keys typed, as _fuel",
      "Q9: shared code families, local constants", "Q5: NORMS describes NumPy inside blocks"]],
    [fa.FaUsers, H.accent5, "For the team", ["Q1: functions or classes", "Q7: loops over countries, after a survey", "Q12: Coded-only rows in extended/ or in the blocks, and who reviews them"]]];
  for (let i = 0; i < 3; i++) {
    const [Comp, col, h, items] = cols[i], x = M + i * 4.1;
    card(X, s, x, 1.6, 3.9, 5.0, H.lt2, h);
    await circ(X, s, Comp, x + 0.3, 1.85, 0.8, col);
    txt(s, h, x + 1.25, 1.85, 2.5, 0.8, { fs: 19, bold: true, color: H.dk2, valign: "middle" });
    s.addText(bullets(items, { space: 8 }), { x: x + 0.3, y: 2.9, w: 3.35, h: 3.6, fontSize: 14.5, color: H.dk1, margin: 0, valign: "top", isTextBox: true });
  }

  X.section("Close");
  await cardsSlide(X, "DEVELOPING IT", "How Python follows Excel", [
    ["Excel releases", ["A new Excel-AI version is built and checked"], fa.FaLayerGroup, H.accent1],
    ["Re-extract", ["The references are re-extracted from the workbooks"], fa.FaDatabase, H.accent4],
    ["Replicate", ["The AI changes the blocks until every code matches"], fa.FaPython, H.accent5],
    ["Log", ["CHANGELOG.md, CAVEATS.md, TODO.md, a git tag coded-v<version>"], fa.FaBook, H.dk2],
  ], [B("Ask: "), T("\u201CMake Coded CPAT replicate Excel-AI 2.2.5, run the tests and update the changelog.\u201D The rules: coded/NORMS.md; the open work: coded/TODO.md; the process: deck 03.")]);
  otherDecks(X, 4);
  s = X.dark("NEXT STEPS", "Every country, every module, in one call",
    "Code: coded/ · documentation: the website's CPAT Python tab (cpmodelai.github.io/docs) · app: coded/Run_CPAT_App.bat");
  darkList(X, s, ["Replicate Excel-AI 2.1.x before the 2.1 release", "Every country on the real-data editions", "The open design questions (Q1, Q6, Q7, Q9, Q12)",
    "Deploy the app on public data", "Developed in parallel, aligned with Excel-AI regularly"], { fs: 15 });

  return X.write("04_CPAT-AI_Python_latest.pptx");
}

(async () => {
  const want = process.argv.slice(2).map(Number);
  const all = [deckIntro, deckCountry, deckDev, deckPython];
  for (let i = 0; i < all.length; i++) if (!want.length || want.includes(i + 1)) console.log(await all[i]());
})().catch((e) => { console.error(e); process.exit(1); });
