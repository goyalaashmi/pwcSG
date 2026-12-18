// PwC Singapore – Lira Unity proposal deck (Appinventiv branding)
const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const L = require("react-icons/lu");
const path = require("path");
const fs = require("fs");
const { applyTheme } = require(process.env.SKILL + "/scripts/apply_theme.js");

const S = process.env.SCR; // scratchpad
const SHOT = (f) => path.join(S, "shots", f);
const OUT = process.argv[2];

const HEX = {
  ink: "0F0F0F", white: "FFFFFF", grey: "4A4A49", tint: "EEF3FF",
  blue: "1163FB", deep: "0C4FCB", sky: "5E96FE", red: "E5383B", amber: "F2B705", green: "12A27A",
  mute: "8A8A88", line: "D9DEE8",
};
const THEME = {
  name: "Appinventiv Enterprise",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: HEX.ink, lt1: HEX.white, dk2: HEX.grey, lt2: HEX.tint,
    accent1: HEX.blue, accent2: HEX.deep, accent3: HEX.sky, accent4: HEX.red, accent5: HEX.amber, accent6: HEX.green,
    hlink: HEX.blue, folHlink: HEX.deep,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.author = "Appinventiv";
pres.company = "Appinventiv";
pres.title = "Lira Unity – Agentic Tax Workflow Automation for PwC Singapore";
const C = pres.SchemeColor;
const BLUE = C.accent1, DEEP = C.accent2, SKY = C.accent3, RED = C.accent4, AMBER = C.accent5, GREEN = C.accent6;
const INK = C.text1, GREY = C.text2, WHITE = C.background1, TINT = C.background2;

const W = 13.333, MX = 0.6, CW = W - 2 * MX;
const LOGO_DARK = path.join(S, "brand", "appi-blue-dark-logo.png");
const LOGO_WHITE = path.join(S, "brand", "appi-blue-wht-logo.png");
const LOGO_R = 2438 / 531;

// ---------- icons ----------
const ICONS = {};
async function icon(name, hex) {
  const key = name + hex;
  if (ICONS[key]) return ICONS[key];
  const Comp = L[name];
  if (!Comp) throw new Error("icon " + name);
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + hex, size: 256, strokeWidth: 1.75 }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  ICONS[key] = "image/png;base64," + buf.toString("base64");
  return ICONS[key];
}

// ---------- layouts ----------
const FOOT = "Lira Unity for PwC Singapore  |  Confidential – draft for discussion";
pres.defineSlideMaster({
  title: "COVER",
  background: { color: HEX.ink },
  objects: [],
});
pres.defineSlideMaster({
  title: "DIVIDER",
  background: { color: HEX.ink },
  objects: [
    { image: { path: LOGO_WHITE, x: MX, y: 6.85, w: 0.25 * LOGO_R, h: 0.25 } },
    { placeholder: { options: { name: "num", type: "body", x: MX, y: 1.2, w: 4, h: 2.0, fontFace: "Arial", fontSize: 120, bold: true, color: BLUE, margin: 0, valign: "top", align: "left" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 3.45, w: 9.5, h: 1.0, fontFace: "Arial", fontSize: 40, bold: true, color: WHITE, margin: 0, valign: "top", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: MX, y: 4.55, w: 8.5, h: 1.6, fontSize: 16, color: "BFC6D4", margin: 0, valign: "top", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: HEX.white },
  margin: [0.5, 0.6, 0.75, 0.6],
  objects: [
    { image: { path: LOGO_DARK, x: MX, y: 7.0, w: 0.2 * LOGO_R, h: 0.2 } },
    { text: { text: FOOT, options: { x: MX + 0.2 * LOGO_R + 0.25, y: 6.98, w: 7, h: 0.25, fontSize: 9, color: HEX.mute, margin: 0, valign: "middle" } } },
    { placeholder: { options: { name: "kicker", type: "body", x: MX, y: 0.32, w: 7.5, h: 0.3, fontFace: "Arial", fontSize: 11, bold: true, color: BLUE, charSpacing: 1.5, margin: 0, valign: "middle" }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.66, w: CW, h: 0.82, fontFace: "Arial", fontSize: 24, bold: true, color: INK, margin: 0, valign: "top", align: "left" }, text: "" } },
  ],
  slideNumber: { x: W - MX - 0.5, y: 6.98, w: 0.5, h: 0.25, fontSize: 9, color: "8A8A88", align: "right" },
});

// ---------- helpers ----------
const REVIEW = []; // register of items flagged for review
let curSection = "";
function section(t) { pres.addSection({ title: t }); curSection = t; }

const INTERNAL = process.env.INTERNAL === "1";
// evidence levels: D = shown in the demo videos; P = platform capability, configured in discovery; X = proposed approach, confirmed in discovery
const LEVELS = {
  D: { t: "DEMONSTRATED", fill: HEX.green, color: HEX.white, long: "Demonstrated", desc: "Shown working in the recorded demos" },
  P: { t: "PLATFORM CAPABILITY", fill: HEX.blue, color: HEX.white, long: "Platform capability", desc: "Part of Lira Unity (visible in the demo or in the product documentation); configured for PwC in discovery" },
  X: { t: "PROPOSED APPROACH", fill: HEX.amber, color: HEX.ink, long: "Proposed approach", desc: "Our recommended design for PwC; confirmed in discovery as configuration, a small build or out of scope" },
};
function lvW(k) { return 0.32 + LEVELS[k].t.length * 0.072; }
function level(s, x, y, k, note) {
  const L0 = LEVELS[k], w = lvW(k);
  s.addText(L0.t, {
    shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, x, y, w, h: 0.24,
    fill: { color: L0.fill }, line: { color: L0.fill, width: 0.5 }, color: L0.color, fontSize: 8.5, bold: true,
    align: "center", valign: "middle", margin: 0, charSpacing: 0.5, isTextBox: true, objectName: "Evidence level",
  });
  if (note) REVIEW.push({ slide: pres.slides.length, note, k });
  return w;
}
// internal-only note for the review register (nothing shown on the slide)
function note(text) { REVIEW.push({ slide: pres.slides.length, note: text, k: null }); }
function content(kicker, title, ask, lv) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: curSection });
  s.addText(kicker.toUpperCase(), { placeholder: "kicker" });
  s.addText(title, { placeholder: "title" });
  const aw = ask ? askChip(s, ask) : 0;
  if (lv) level(s, W - MX - aw - (ask ? 0.12 : 0) - lvW(lv), 0.33, lv);
  return s;
}
function askChip(s, text) {
  const t = "PwC ask  ·  " + text;
  const w = Math.min(5.2, 0.3 + t.length * 0.072);
  s.addText(t, {
    shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.13, x: W - MX - w, y: 0.3, w, h: 0.3,
    fill: { color: TINT }, line: { color: BLUE, width: 0.75 }, color: DEEP, fontSize: 10, bold: true,
    align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "PwC ask",
  });
  return w;
}
// yellow "to verify" pill; registers the note
function verify(s, x, y, note, label = "TO VERIFY") {
  const w = 0.25 + label.length * 0.075;
  s.addText(label, {
    shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, x, y, w, h: 0.24,
    fill: { color: AMBER }, line: { color: AMBER, width: 0.5 }, color: INK, fontSize: 8.5, bold: true,
    align: "center", valign: "middle", margin: 0, charSpacing: 0.5, isTextBox: true, objectName: "Review flag",
  });
  if (note) REVIEW.push({ slide: pres.slides.length, note });
  return w;
}
function marker(s, x, y, n, d = 0.34) {
  s.addText(String(n), {
    shape: pres.shapes.OVAL, x: x - d / 2, y: y - d / 2, w: d, h: d, fill: { color: BLUE },
    line: { color: WHITE, width: 1.5 }, color: WHITE, fontSize: 11, bold: true, align: "center", valign: "middle", margin: 0,
    shadow: { type: "outer", color: "000000", opacity: 0.35, blur: 4, offset: 1, angle: 90 }, isTextBox: true, objectName: "Marker " + n,
  });
}
// screenshot with frame + markers at fractional positions
function shot(s, file, x, y, w, marks = [], aspect = 960 / 1696, label) {
  const h = w * aspect;
  s.addShape(pres.shapes.RECTANGLE, { x: x - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: WHITE }, line: { color: HEX.line, width: 0.75 },
    shadow: { type: "outer", color: "1B2A4A", opacity: 0.18, blur: 10, offset: 3, angle: 90 }, objectName: "Screenshot frame" });
  s.addImage({ path: SHOT(file), x, y, w, h, altText: label || "Screenshot from the Lira Unity demo" });
  marks.forEach((m, i) => marker(s, x + m[0] * w, y + m[1] * h, i + 1));
  return { x, y, w, h };
}
// numbered callout list
function callouts(s, items, x, y, w, opts = {}) {
  const gap = opts.gap ?? 0.12;
  const rowH = opts.rowH ?? 0.78;
  items.forEach((it, i) => {
    const yy = y + i * (rowH + gap);
    marker(s, x + 0.17, yy + 0.19, i + 1);
    s.addText([
      { text: it[0], options: { bold: true, color: INK, fontSize: opts.fs ?? 13, breakLine: true } },
      { text: it[1], options: { color: GREY, fontSize: (opts.fs ?? 13) - 1 } },
    ], { x: x + 0.45, y: yy, w: w - 0.45, h: rowH, valign: "top", margin: 0, isTextBox: true, paraSpaceAfter: 2 });
    if (it[2]) level(s, x + w - lvW(it[2][0]), yy - 0.02, it[2][0], it[2][1]);
  });
}
async function card(s, x, y, w, h, o) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: o.fill || WHITE }, line: { color: o.line || HEX.line, width: 0.75 },
    shadow: o.flat ? undefined : { type: "outer", color: "1B2A4A", opacity: 0.1, blur: 8, offset: 2, angle: 90 }, objectName: "Card " + (o.title || "") });
  let ty = y + 0.2;
  if (o.icon) {
    s.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + 0.22, w: 0.52, h: 0.52, fill: { color: o.iconBg || TINT }, line: { color: o.iconBg || TINT } });
    s.addImage({ data: await icon(o.icon, o.iconHex || HEX.blue), x: x + 0.34, y: y + 0.34, w: 0.28, h: 0.28, altText: o.title || "" });
    ty = o.iconInline ? y + 0.22 : y + 0.88;
  }
  const tx = o.icon && o.iconInline ? x + 0.88 : x + 0.24;
  const tw = w - (tx - x) - 0.2;
  const runs = [];
  if (o.title) runs.push({ text: o.title, options: { bold: true, fontSize: o.tfs || 14, color: o.tcolor || INK, breakLine: !!o.body } });
  if (o.body) {
    if (Array.isArray(o.body)) o.body.forEach((b, i) => runs.push({ text: b, options: { fontSize: o.fs || 12, color: o.bcolor || GREY, bullet: { indent: 12 }, breakLine: i < o.body.length - 1, paraSpaceBefore: i === 0 ? 4 : 2 } }));
    else runs.push({ text: o.body, options: { fontSize: o.fs || 12, color: o.bcolor || GREY, paraSpaceBefore: 4 } });
  }
  s.addText(runs, { x: tx, y: ty, w: tw, h: y + h - ty - 0.12, valign: "top", margin: 0, isTextBox: true });
  if (o.level) level(s, x + w - lvW(o.level[0]) - 0.12, o.levelTop ? y + 0.14 : y + h - 0.34, o.level[0], o.level[1]);
}
const DISCLAIMER = "Illustrative only. This reply was drafted by the AI agent from synthetic sample data created for the demo. No tax analysis or audit was performed, and the content is for reference only. In live use, every reply is formed from a thorough analysis of the client’s records and is completed, reviewed and approved by the stakeholders at every stage (preparer, engagement leader and client) before it is submitted to IRAS.";
async function disclaimer(s, x, y, w, h) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: AMBER, transparency: 82 }, line: { color: AMBER, width: 1 }, objectName: "Disclaimer" });
  s.addImage({ data: await icon("LuInfo", "8A6A00"), x: x + 0.14, y: y + 0.14, w: 0.26, h: 0.26, altText: "Disclaimer" });
  s.addText([{ text: "Sample data disclaimer  ", options: { bold: true, color: INK } }, { text: DISCLAIMER, options: { color: GREY } }],
    { x: x + 0.52, y: y + 0.06, w: w - 0.64, h: h - 0.12, fontSize: 10.5, margin: 0, valign: "middle", isTextBox: true });
}
function pill(s, text, x, y, w, fill, color = WHITE, fs = 10, h = 0.28) {
  s.addText(text, { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.12, x, y, w, h, fill: { color: fill }, line: { color: fill },
    color, fontSize: fs, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
}
function arrow(s, x1, y1, x2, y2, color = HEX.blue, w = 1.5, dash) {
  s.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1) || 0.001, h: Math.abs(y2 - y1) || 0.001,
    flipH: x2 < x1, flipV: y2 < y1, line: { color, width: w, endArrowType: "triangle", dashType: dash || "solid" } });
}
function divider(num, title, body) {
  const s = pres.addSlide({ masterName: "DIVIDER", sectionTitle: curSection });
  s.addText(num, { placeholder: "num" });
  s.addText(title, { placeholder: "title" });
  if (body) s.addText(body, { placeholder: "body" });
  // motif: Appinventiv "A" chevron, outlined
  s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 8.9, y: 1.1, w: 4.0, h: 4.9, fill: { color: HEX.ink }, line: { color: BLUE, width: 2.5 }, objectName: "Motif" });
  s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 9.9, y: 2.6, w: 2.0, h: 2.45, fill: { color: BLUE, transparency: 80 }, line: { color: SKY, width: 1 }, objectName: "Motif inner" });
  return s;
}
function table(s, rows, x, y, w, colW, o = {}) {
  const fs = o.fs || 11;
  const data = rows.map((r, ri) => r.map((c, ci) => {
    const cell = typeof c === "object" && c !== null && !Array.isArray(c) ? c : { text: String(c) };
    const head = ri === 0;
    return {
      text: cell.text, options: Object.assign({
        bold: head || (ci === 0 && o.boldFirst !== false), color: head ? WHITE : (ci === 0 ? INK : GREY),
        fill: { color: head ? (o.headFill || INK) : (ri % 2 === 0 ? TINT : WHITE) }, fontSize: head ? fs : fs,
        valign: "middle", align: (ci > 0 && o.center) ? "center" : "left", margin: [3, 6, 3, 6],
      }, cell.options || {}),
    };
  }));
  s.addTable(data, { x, y, w, colW, border: { type: "solid", pt: 0.5, color: HEX.line }, rowH: o.rowH, autoPage: false });
}

// ======================================================================
async function build() {
  // ---------------- COVER ----------------
  section("Introduction");
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: curSection });
    s.addImage({ path: LOGO_WHITE, x: MX, y: 0.55, w: 0.36 * LOGO_R, h: 0.36 });
    s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 8.3, y: 0.9, w: 4.6, h: 5.7, fill: { color: HEX.ink }, line: { color: BLUE, width: 3 } });
    s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 9.45, y: 2.65, w: 2.3, h: 2.85, fill: { color: BLUE, transparency: 78 }, line: { color: SKY, width: 1 } });
    s.addText("PROPOSAL FOR PwC SINGAPORE  ·  TAX", { x: MX, y: 2.05, w: 8, h: 0.35, fontSize: 13, bold: true, color: BLUE, charSpacing: 2, margin: 0, isTextBox: true });
    s.addText("Agentic tax workflow automation, with people in control", { x: MX, y: 2.5, w: 7.6, h: 1.9, fontFace: "Arial", fontSize: 38, bold: true, color: WHITE, margin: 0, valign: "top", isTextBox: true });
    s.addText("A co-pilot platform on Lira Unity: AI agents prepare the work, your teams review and decide, and clients approve before anything is filed.", { x: MX, y: 4.5, w: 7.3, h: 0.9, fontSize: 16, color: "BFC6D4", margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Functional, technical and commercial proposal", options: { bold: true, color: WHITE, breakLine: true } },
      { text: "Revised December 2026, after our second session  ·  Draft for discussion", options: { color: "8A93A6" } },
    ], { x: MX, y: 5.85, w: 7, h: 0.7, fontSize: 12, margin: 0, isTextBox: true });
  }

  // ---------------- AGENDA ----------------
  {
    const s = content("Contents", "What this document covers");
    const items = [
      ["", "Executive summary", "The proposal on one page, and what changed since our last version"],
      ["01", "Context and problem statement", "Why tax correspondence needs a co-pilot, not another tool"],
      ["02", "Solution overview", "Lira Unity, the co-pilot model, the end-to-end flow and data flow"],
      ["03", "Functional solution", "Configure with Lira, roles, workflow, approvals, agents, guardrails, client sign-off, connectors"],
      ["04", "Technical solution", "Three hosting options, Azure infrastructure, three environments, HA, updates, security"],
      ["05", "Delivery approach", "Discovery, implementation plan, RACI, support model and risks"],
      ["06", "Market benchmark", "Lira Unity against established products: fit, value and five-year cost"],
      ["07", "Commercial framework", "Three-year cost of each hosting option, optional items, change-request rate"],
      ["08", "Your questions answered", "Every question from our last session and your email"],
      ["09", "Next steps", "Decision and mobilisation"],
    ];
    items.forEach((it, i) => {
      const y = 1.58 + i * 0.5;
      s.addText(it[0] || "—", { x: MX, y, w: 0.9, h: 0.46, fontFace: "Arial", fontSize: 20, bold: true, color: BLUE, margin: 0, valign: "middle", isTextBox: true });
      s.addText([{ text: it[1], options: { bold: true, fontSize: 14, color: INK, breakLine: true } }, { text: it[2], options: { fontSize: 11, color: GREY } }],
        { x: MX + 1.0, y, w: 7.2, h: 0.48, margin: 0, valign: "middle", isTextBox: true });
      s.addShape(pres.shapes.LINE, { x: MX, y: y + 0.48, w: 8.2, h: 0, line: { color: HEX.line, width: 0.75 } });
    });
    // reading guide
    s.addShape(pres.shapes.RECTANGLE, { x: 9.3, y: 1.62, w: 3.43, h: 5.0, fill: { color: TINT }, line: { color: TINT } });
    s.addText("How to read this deck", { x: 9.52, y: 1.78, w: 3.0, h: 0.35, fontSize: 14, bold: true, color: INK, margin: 0, isTextBox: true });
    s.addText("Every capability carries one of three labels, so it is clear what you saw working and what is configured or confirmed once the project starts.",
      { x: 9.52, y: 2.15, w: 3.0, h: 0.95, fontSize: 11, color: GREY, margin: 0, valign: "top", isTextBox: true });
    ["D", "P", "X"].forEach((k, i) => {
      const y = 3.15 + i * 0.86;
      level(s, 9.52, y, k);
      s.addText(LEVELS[k].desc, { x: 9.52, y: y + 0.28, w: 3.0, h: 0.52, fontSize: 10, color: GREY, margin: 0, valign: "top", isTextBox: true });
    });
    pill(s, "PwC ask  ·  requirement", 9.52, 5.83, 2.0, WHITE, DEEP, 9, 0.26);
    s.addText("shows which of your requirements a slide answers", { x: 9.52, y: 6.12, w: 3.0, h: 0.4, fontSize: 10, color: GREY, margin: 0, valign: "top", isTextBox: true });
  }

  // ---------------- EXECUTIVE SUMMARY ----------------
  section("Executive summary");
  {
    const s = content("Executive summary", "A co-pilot for tax correspondence: agents prepare, PwC people decide, clients approve");
    const blocks = [
      ["The problem", "LuTriangleAlert", "IRAS letters arrive in shared mailboxes and move by email from triage to drafting, review and client approval. Deadlines are tracked by hand, and the evidence of who approved what is scattered."],
      ["What we propose", "LuWorkflow", "Lira Unity, an agentic workflow platform, configured for PwC: agents read and match each letter, draft a first reply and chase deadlines. Processes are described in plain English and Lira builds them. PwC’s hierarchy reviews and signs off, and the client approves by email, on a private page or in Teams."],
      ["Why it is safe", "LuShieldCheck", "Nothing leaves the firm without a person signing it. Department and engagement walls, append-only audit history, versioned workflows and a privately hosted model keep PwC in control."],
      ["Why it lasts", "LuSettings2", "Roles, approval steps, rules, letter types and YA changes are configuration, not code, so annual changes need no rebuild."],
    ];
    for (let i = 0; i < blocks.length; i++) {
      const y = 1.68 + i * 1.18;
      s.addShape(pres.shapes.OVAL, { x: MX, y: y + 0.05, w: 0.56, h: 0.56, fill: { color: i === 3 ? GREEN : (i === 0 ? RED : BLUE) }, line: { color: WHITE } });
      s.addImage({ data: await icon(blocks[i][1], HEX.white), x: MX + 0.14, y: y + 0.19, w: 0.28, h: 0.28 });
      s.addText([{ text: blocks[i][0], options: { bold: true, fontSize: 15, color: INK, breakLine: true } }, { text: blocks[i][2], options: { fontSize: 12, color: GREY } }],
        { x: MX + 0.8, y, w: 6.95, h: 1.08, margin: 0, valign: "top", isTextBox: true });
    }
    // right panel
    s.addShape(pres.shapes.RECTANGLE, { x: 8.6, y: 1.68, w: 4.13, h: 4.95, fill: { color: INK }, line: { color: INK } });
    s.addText("Where we are", { x: 8.85, y: 1.85, w: 3.7, h: 0.35, fontSize: 14, bold: true, color: WHITE, margin: 0, isTextBox: true });
    const facts = [
      ["3", "recorded demos: a process configured from one description, a client who approves, a client who asks for a change"],
      ["3", "hosting options: we host; we host with data in PwC’s Azure; PwC hosts"],
      ["3", "environments in every option: development, staging and production"],
      ["600", "PwC users in scope, with 7 years of compliance history to migrate"],
    ];
    facts.forEach((f, i) => {
      const y = 2.32 + i * 0.82;
      s.addText(f[0], { x: 8.85, y, w: 1.0, h: 0.62, fontFace: "Arial", fontSize: 26, bold: true, color: SKY, margin: 0, valign: "middle", isTextBox: true });
      s.addText(f[1], { x: 9.85, y, w: 2.7, h: 0.62, fontSize: 11, color: "DCE6FF", margin: 0, valign: "middle", isTextBox: true });
    });
    s.addText([{ text: "The ask  ", options: { bold: true, color: WHITE } }, { text: "Choose a hosting option and start a paid discovery phase, in which every item labelled platform capability or proposed approach is configured or confirmed.", options: { color: "DCE6FF" } }],
      { x: 8.85, y: 5.65, w: 3.7, h: 0.9, fontSize: 11, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("Executive summary  ·  Value", "What PwC gains: capacity, deadline certainty, defensible evidence and a platform that adapts each year");
    const ben = [
      ["LuTimer", "Faster first drafts", "Letters are read, matched and drafted on arrival, so preparers start from a structured draft with the questions already set out, not a blank page.", "Draft turnaround"],
      ["LuCalendarCheck", "No missed IRAS deadlines", "Every letter has a due date, stage SLAs and a daily deadline watch that escalates before IRAS can finalise on the information it has.", "On-time replies"],
      ["LuUsers", "More capacity, same headcount", "Agents take the reading, filing, matching and chasing. Seniors and managers spend their time on the tax position.", "Hours per letter"],
      ["LuFileCheck", "Defensible evidence", "Who drafted, reviewed, signed and approved each reply, on which version of the process, is kept in an append-only history.", "Audit preparation time"],
      ["LuEye", "Management visibility", "Department heads see what is due, overdue or stuck, by team and by client, without asking for status by email.", "Status requests"],
      ["LuRefreshCw", "Change without re-investment", "New YA rules, letter types, roles and approval steps are configured by PwC administrators and versioned.", "Change lead time"],
    ];
    for (let i = 0; i < ben.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      const x = MX + c * 4.1, y = 1.72 + r * 2.42;
      await card(s, x, y, 3.93, 2.25, { icon: ben[i][0], iconInline: true, title: ben[i][1], body: ben[i][2], fs: 11.5, tfs: 13.5 });
      s.addText([{ text: "Measure in pilot: ", options: { bold: true, color: DEEP } }, { text: ben[i][3] + "  [baseline · target]", options: { color: GREY } }],
        { x: x + 0.24, y: y + 1.82, w: 3.5, h: 0.3, fontSize: 10, margin: 0, isTextBox: true });
    }
    s.addText("We have not put numbers on these benefits. PwC’s baseline is measured in discovery and the targets are agreed for the pilot.", { x: MX, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("Executive summary  ·  What changed", "What changed since our last proposal, following our second session and your email");
    const ch = [
      ["LuSparkles", "Configure with Lira", "A new recorded demo: Tax Operations describes the IRAS letter process in plain English, Lira asks three questions, proposes the flow and agents, tests them in the sandbox, and the department head approves.", "Section 03"],
      ["LuServer", "Three hosting options", "Appinventiv hosts; Appinventiv hosts with PwC’s data in PwC’s Azure; or PwC hosts. Each with where processing happens and where data lives.", "Section 04"],
      ["LuLayers", "Three environments", "Development, staging and production in every option, with approved, versioned promotion between them.", "Section 04"],
      ["LuCloud", "Azure infrastructure", "Recommended Azure services and GPU sizes for each environment when PwC hosts, plus HA, DR and the update model.", "Section 04"],
      ["LuReceipt", "Three-year commercials", "The same cost structure for each option over three years: subscription, maintenance, professional services and the change-request rate, with optional items.", "Section 07"],
      ["LuMessageCircleQuestion", "Your questions answered", "Every question from the session and your email, answered with its status: demonstrated, platform capability or proposed approach.", "Section 08"],
    ];
    for (let i = 0; i < ch.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      const x = MX + c * 4.1, y = 1.72 + r * 2.42;
      await card(s, x, y, 3.93, 2.25, { icon: ch[i][0], iconInline: true, title: ch[i][1], body: ch[i][2], fs: 11.5, tfs: 13.5 });
      s.addText(ch[i][3], { x: x + 0.24, y: y + 1.88, w: 3.5, h: 0.28, fontSize: 10, bold: true, color: DEEP, margin: 0, isTextBox: true });
    }
  }

  // ======================= 01 CONTEXT =======================
  section("01 Context");
  divider("01", "Context and problem statement", "Tax correspondence is high-stakes, deadline-driven work that still runs on mailboxes, email threads and spreadsheets.");

  {
    const s = content("01  Context", "Today, every IRAS letter starts a manual chain of triage, drafting, review and chasing");
    // left: the manual journey
    const steps = [
      ["LuInbox", "Letters land in shared mailboxes", "Someone has to read, classify and match each letter to the client, the UEN and the engagement team"],
      ["LuFileText", "Drafts start from a blank page", "Facts sit across the DMS, working papers and email, so preparers re-key them into every reply"],
      ["LuUsers", "Reviews move by email", "Associate → senior → manager → engagement leader, with little visibility of where a letter is stuck"],
      ["LuMail", "Client approval is a thread", "Versions get confused, and there is no single record of who approved which wording, or when"],
      ["LuCalendarClock", "Deadlines are tracked by hand", "IRAS may finalise the assessment on the information it has if a reply is late"],
    ];
    for (let i = 0; i < steps.length; i++) {
      const y = 1.72 + i * 0.98;
      s.addShape(pres.shapes.OVAL, { x: MX, y, w: 0.56, h: 0.56, fill: { color: TINT }, line: { color: TINT } });
      s.addImage({ data: await icon(steps[i][0], HEX.blue), x: MX + 0.14, y: y + 0.14, w: 0.28, h: 0.28 });
      s.addText([{ text: steps[i][1], options: { bold: true, fontSize: 14, color: INK, breakLine: true } }, { text: steps[i][2], options: { fontSize: 12, color: GREY } }],
        { x: MX + 0.78, y: y - 0.04, w: 6.6, h: 0.82, margin: 0, valign: "top", isTextBox: true });
    }
    // right: IRAS quote + scale
    s.addShape(pres.shapes.RECTANGLE, { x: 8.35, y: 1.72, w: 4.38, h: 2.25, fill: { color: INK }, line: { color: INK } });
    s.addText([
      { text: "“If we do not hear from you by then, we may finalise the assessment on the information available.”", options: { italic: true, fontSize: 15, color: WHITE, breakLine: true } },
      { text: "IRAS general tax query, specimen used in the demo", options: { fontSize: 10, color: "8A93A6" } },
    ], { x: 8.6, y: 1.9, w: 3.9, h: 1.9, margin: 0, valign: "middle", isTextBox: true });
    const stats = [["600", "PwC users to license"], ["7 yrs", "of filing history to migrate"], ["~4,000", "active compliance records"]];
    stats.forEach((st, i) => {
      const y = 4.2 + i * 0.86;
      s.addText(st[0], { x: 8.35, y, w: 1.75, h: 0.7, fontFace: "Arial", fontSize: 30, bold: true, color: BLUE, margin: 0, valign: "middle", isTextBox: true });
      s.addText(st[1], { x: 10.15, y, w: 2.6, h: 0.7, fontSize: 13, color: GREY, margin: 0, valign: "middle", isTextBox: true });
    });
    s.addNotes("Scale figures are from the PwC brief: 600 user licences, seven years of filing data, about 4,000 active records, compliance data only.");
  }

  {
    const s = content("01  Context", "PwC needs a platform that adds AI capacity without giving up control, confidentiality or flexibility");
    const reqs = [
      ["LuHand", "Co-pilot, not autopilot", "Agents do the preparation. People make every decision that matters and sign off before anything leaves the firm."],
      ["LuSettings2", "Configure, don’t rebuild", "Tax rules, YA computations, roles and approval steps change every year. Changes must be configuration, with no new build."],
      ["LuShieldCheck", "Confidential by design", "Department and client-level walls, data that stays within agreed boundaries, and full evidence for regulators."],
      ["LuUsers", "Built for the hierarchy", "Work goes up the ladder from associate to engagement leader, with cover for leave, reassignment and movement back and forth."],
      ["LuFileCheck", "Clients sign off simply", "Clients see only what is sent to them, approve or ask for changes, and every round is kept."],
      ["LuPlug", "Connects to the estate", "Mailboxes, DMS (Nextcloud or SharePoint), upstream and downstream systems, and 7 years of history brought across."],
    ];
    for (let i = 0; i < reqs.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      await card(s, MX + c * 4.1, 1.75 + r * 2.5, 3.93, 2.3, { icon: reqs[i][0], title: reqs[i][1], body: reqs[i][2], fs: 12 });
    }
  }

  // ======================= 02 SOLUTION OVERVIEW =======================
  section("02 Solution overview");
  divider("02", "Solution overview", "Lira Unity is the agentic workflow platform Appinventiv delivers for PwC: workflows, agents, rules and connectors are configured, not coded.");

  {
    const s = content("02  Solution overview", "Lira Unity brings workflow, agents, data and governance together in one configurable platform", "Low-code, configurable platform", "P");
    // layered architecture-style capability map
    const layers = [
      { name: "Experience", fill: INK, tc: WHITE, mods: ["Tray (my tasks, my group, watching)", "Client records and contacts", "Letter workspace", "Client approval page", "Ask your data (chat)", "Reports and dashboards"] },
      { name: "Workflow and rules", fill: BLUE, tc: WHITE, mods: ["Workflow designer (stages, owners, SLAs)", "Rules in plain language", "Data designer (forms, fields)", "Staff roles", "Version history and rollback", "Dev → Test → Prod"] },
      { name: "Agents", fill: DEEP, tc: WHITE, mods: ["Agent Studio (identity, playbook)", "Triggers and schedules", "Tools, knowledge and memory", "Autonomy: autonomous, supervised, approval-gated", "Run log for every execution", "Org hierarchy for agents"] },
      { name: "Connect", fill: SKY, tc: INK, mods: ["Integrations (121 connectors in catalogue)", "Pipelines", "Event Hub", "Migration Hub", "API, quota and users", "Email, voice, WhatsApp channels"] },
      { name: "Govern and platform", fill: TINT, tc: INK, mods: ["Departments and access roles", "Single sign-on", "Append-only audit history", "Lira LLM (private deployment)", "Billing and tokens", "Branding and settings"] },
    ];
    layers.forEach((ly, i) => {
      const y = 1.68 + i * 0.98;
      s.addText(ly.name, { shape: pres.shapes.RECTANGLE, x: MX, y, w: 2.2, h: 0.86, fill: { color: ly.fill }, line: { color: ly.fill }, color: ly.tc, fontSize: 13, bold: true, valign: "middle", margin: 8, isTextBox: true });
      ly.mods.forEach((m, j) => {
        const x = MX + 2.32 + j * 1.635;
        s.addText(m, { shape: pres.shapes.RECTANGLE, x, y, w: 1.56, h: 0.86, fill: { color: WHITE }, line: { color: HEX.line, width: 0.75 }, color: INK, fontSize: 10.5, align: "center", valign: "middle", margin: 4, isTextBox: true });
      });
    });
    s.addText("Module names as shown in the Lira Unity navigation in the demo. Technical architecture follows in section 04.", { x: MX, y: 6.6, w: 9, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("02  Solution overview", "Co-pilot model: agents prepare, people decide, clients approve", "Agents assist; humans take the final decision");
    const cols = [
      { t: "AI agents prepare", ic: "LuBot", fill: TINT, items: ["Watch the central IRAS mailbox", "Read and classify each letter", "Match the client by UEN and find the team", "Summarise the questions and the deadline", "Draft a first reply, leaving placeholders for facts", "File originals and signed replies in the DMS", "Send reminders and escalations"] },
      { t: "PwC teams decide", ic: "LuUserCheck", fill: TINT, items: ["Fill in client facts from working papers", "Review and correct the draft", "Engagement leader signs off", "Send back, redirect or reassign at any stage", "Submit to IRAS and record the reference", "Own every judgement on the tax position"] },
      { t: "Clients approve", ic: "LuFileCheck", fill: TINT, items: ["Receive the signed reply on a private link", "See the key facts, the reply and the signed copy", "Approve, or ask for changes with a comment", "Approve the revised version", "Every decision is time-stamped on the record"] },
    ];
    for (let i = 0; i < 3; i++) {
      const x = MX + i * 4.1, w = 3.93;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w, h: 4.35, fill: { color: cols[i].fill }, line: { color: cols[i].fill } });
      s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 1.92, w: 0.56, h: 0.56, fill: { color: i === 0 ? BLUE : (i === 1 ? INK : GREEN) }, line: { color: WHITE, width: 0 } });
      s.addImage({ data: await icon(cols[i].ic, HEX.white), x: x + 0.39, y: 2.06, w: 0.28, h: 0.28 });
      s.addText(cols[i].t, { x: x + 0.95, y: 1.92, w: w - 1.1, h: 0.56, fontSize: 17, bold: true, color: INK, margin: 0, valign: "middle", isTextBox: true });
      s.addText(cols[i].items.map((t, j) => ({ text: t, options: { bullet: { indent: 14 }, breakLine: j < cols[i].items.length - 1, paraSpaceAfter: 5 } })),
        { x: x + 0.25, y: 2.7, w: w - 0.45, h: 3.25, fontSize: 13, color: INK, margin: 0, valign: "top", isTextBox: true });
      if (i < 2) s.addImage({ data: await icon("LuChevronRight", HEX.blue), x: x + w - 0.06, y: 3.7, w: 0.25, h: 0.25 });
    }
    // autonomy bar
    s.addText([
      { text: "Autonomy is set per agent: ", options: { bold: true, color: INK } },
      { text: "Autonomous (acts without asking), Supervised, or Approval-gated. For PwC, agents act on their own only for reading, filing and reminders. Anything that leaves the firm needs a person to sign it off.", options: { color: GREY } },
    ], { x: MX, y: 6.22, w: CW, h: 0.55, fontSize: 12, margin: 0, valign: "middle", isTextBox: true });
  }

  {
    const s = content("02  Solution overview", "End to end, one IRAS letter moves through five configured stages, from mailbox to submission", "Workflow from intake to client", "D");
    // swimlanes
    const lanes = [["Agents", BLUE], ["Tax Operations", GREY], ["Engagement team", INK], ["Engagement leader", DEEP], ["Client", GREEN]];
    const top = 1.72, lh = 0.86, lx = MX, lw = 1.7, gx = MX + 1.8, gw = CW - 1.8;
    lanes.forEach((ln, i) => {
      const y = top + i * lh;
      s.addShape(pres.shapes.RECTANGLE, { x: gx, y, w: gw, h: lh - 0.06, fill: { color: i % 2 ? WHITE : TINT }, line: { color: HEX.line, width: 0.5 } });
      s.addText(ln[0], { shape: pres.shapes.RECTANGLE, x: lx, y, w: lw, h: lh - 0.06, fill: { color: ln[1] }, line: { color: ln[1] }, color: WHITE, fontSize: 11.5, bold: true, valign: "middle", margin: 7, isTextBox: true });
    });
    const box = (lane, col, text, o = {}) => {
      const x = gx + 0.1 + col * 1.47, y = top + lane * lh + 0.08, w = 1.36, h = lh - 0.22;
      s.addText(text, { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, x, y, w, h, fill: { color: o.fill || WHITE }, line: { color: o.line || BLUE, width: 1, dashType: o.dash || "solid" }, color: o.color || INK, fontSize: 9, bold: !!o.bold, align: "center", valign: "middle", margin: 3, isTextBox: true });
      return { x, y, w, h };
    };
    const a = box(0, 0, "Intake Agent reads letter, classifies, matches UEN, drafts reply, files original");
    const b = box(1, 1, "Stage 1 (only if no match): Match the client · 1 day", { dash: "dash" });
    const c = box(2, 2, "Stage 2: Draft the reply · fill facts · 5 days");
    const d = box(3, 3, "Stage 3: Review and sign-off · signed PDF · 2 days");
    const e = box(0, 4, "DMS Filing Agent files signed reply", {});
    const f = box(4, 4, "Stage 4: Client approval on private link · 3 days");
    const g = box(2, 5, "Stage 5: Submit to IRAS · record date and reference · 2 days");
    const h = box(0, 6, "Deadline Watch Agent: daily reminders and escalation", { dash: "dash" });
    arrow(s, a.x + a.w, a.y + a.h / 2, b.x, b.y + b.h / 2);
    arrow(s, b.x + b.w / 2, b.y + b.h, c.x, c.y + c.h / 2);
    arrow(s, c.x + c.w, c.y + c.h / 2, d.x, d.y + d.h / 2);
    arrow(s, d.x + d.w, d.y + d.h / 2, f.x, f.y + f.h / 2);
    arrow(s, d.x + d.w, d.y + 0.05, e.x + 0.2, e.y + e.h, HEX.sky, 1.25, "dash");
    arrow(s, f.x + f.w, f.y + 0.1, g.x + 0.3, g.y + g.h);
    // send-back loop label
    s.addText("Client asks for changes → back to Stage 2 with the comment; old link stops working", { x: gx + 2.1, y: top + 5 * lh + 0.02, w: 6.6, h: 0.3, fontSize: 10, italic: true, color: RED, margin: 0, isTextBox: true });
    s.addText("Owners, actions, SLAs and milestones for every stage are configured in the Builder. Day counts are those set in the demo workflow (IRAS letter response v2). An optional department-head approval can be added after Stage 3 (see the approval matrix).", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // End-to-end data flow
  {
    const s = content("02  Solution overview  ·  Data flow", "Upstream to downstream: what data enters, where it is kept and what leaves, at each step", "Upstream and downstream data flows", "P");
    const cols = [
      ["Upstream sources", INK, ["IRAS letters in PwC’s central mailbox (PDF attachments)", "Client master data: UEN, year end, engagement team (practice or CRM system)", "Working papers and prior replies in the DMS", "Migrated history: 7 years of compliance records"]],
      ["Lira Unity processing", BLUE, ["Intake Agent extracts: reference, UEN, letter type, questions, due date", "Letter record created and matched to the client", "Draft reply, edits, sign-offs and client decisions on the record", "Rules and agents fire on record events"]],
      ["Stores inside the boundary", DEEP, ["Records database: letters, clients, stages, decisions", "Document store: originals and signed replies in the DMS", "Append-only history: every action by person, agent, rule or client", "Search index for chat, filtered by each user’s access"]],
      ["Downstream outputs", GREEN, ["Signed reply PDF filed in the DMS", "Client approval page and notifications", "Submission on myTax Portal by a person, with date and reference recorded", "Reports, dashboards and audit exports (CSV)"]],
    ];
    for (let i = 0; i < cols.length; i++) {
      const x = MX + i * 3.08, w = 2.9;
      s.addText(cols[i][0], { shape: pres.shapes.RECTANGLE, x, y: 1.72, w, h: 0.5, fill: { color: cols[i][1] }, line: { color: cols[i][1] }, color: WHITE, fontSize: 13, bold: true, align: "center", valign: "middle", margin: 4, isTextBox: true });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 2.22, w, h: 3.3, fill: { color: TINT }, line: { color: TINT } });
      s.addText(cols[i][2].map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < cols[i][2].length - 1, paraSpaceAfter: 6 } })),
        { x: x + 0.15, y: 2.35, w: w - 0.3, h: 3.1, fontSize: 11.5, color: INK, margin: 0, valign: "top", isTextBox: true });
      if (i < 3) s.addImage({ data: await icon("LuChevronRight", HEX.blue), x: x + w + 0.02, y: 3.7, w: 0.15, h: 0.3 });
    }
    const notes = [
      ["Nothing leaves without a person", "The only outbound paths are the client approval page (after EL sign-off) and the IRAS submission, which a person makes on myTax Portal."],
      ["Retention and legal hold", "Retention periods per record type, archive of closed letters and legal hold on named clients, agreed with PwC Risk in discovery."],
    ];
    notes.forEach((n, i) => s.addText([{ text: n[0] + "  ", options: { bold: true, color: INK } }, { text: n[1], options: { color: GREY } }],
      { x: MX + i * 6.18, y: 5.7, w: 5.95, h: 0.75, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true }));
    level(s, MX + 6.18 + 5.95 - lvW("X"), 6.42, "X", "Retention, archive and legal hold rules per record type are proposed; confirm platform support in discovery.");
    s.addText("Databases, APIs, encryption and hosting boundaries are detailed in section 04.", { x: MX, y: 6.62, w: 6, h: 0.28, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // ======================= 03 FUNCTIONAL =======================
  section("03 Functional solution");
  divider("03", "Functional solution", "How the platform is set up, how work flows through the hierarchy, and how it stays correct, controlled and adaptable year after year.");

  // Demo videos (three recordings)
  {
    const s = content("03  Functional solution  ·  Demo", "Three recorded demos: a process configured from one description, a client who approves, and a client who asks for a change", "How the platform works end to end", "D");
    const vids = [
      { file: "demo3_configure_with_lira.mp4", poster: "poster3.jpg", t: "New: configure with Lira", d: "Lira Compliance. Tax Operations describes the IRAS letter process in plain English; Lira asks three questions, proposes the flow and two agents, tests them in the sandbox, and the department head approves. Three letters then run live.", dur: "5 min 10 s" },
      { file: "demo1_client_approves.mp4", poster: "poster1.jpg", t: "Client approves first time", d: "Harbourline Logistics. One IRAS letter from the mailbox to the client’s approval on a private page, and submission.", dur: "4 min 12 s" },
      { file: "demo2_client_requests_change.mp4", poster: "poster2.jpg", t: "Client asks for a change", d: "Kranji Cold Chain. The client sends the reply back; the team corrects it, the engagement leader signs again and the client approves version 2.", dur: "4 min 58 s" },
    ];
    for (let i = 0; i < 3; i++) {
      const v = vids[i], x = MX + i * 4.1, w = 3.93, vh = w * 9 / 16 * 0.95;
      const cover = "image/jpeg;base64," + fs.readFileSync(path.join(S, "media", v.poster)).toString("base64");
      s.addMedia({ type: "video", path: path.join(S, "media", v.file), x, y: 1.75, w, h: vh, cover });
      if (i === 0) pill(s, "NEW SINCE OUR LAST PROPOSAL", x + 0.1, 1.85, 2.6, BLUE, WHITE, 9, 0.26);
      s.addText([{ text: v.t, options: { bold: true, fontSize: 14, color: INK, breakLine: true } }, { text: v.d, options: { fontSize: 11, color: GREY } }],
        { x, y: 1.85 + vh, w, h: 1.85, margin: 0, valign: "top", isTextBox: true });
      s.addText([{ text: "▶  Watch online: ", options: { bold: true, color: BLUE } }, { text: "[link]", options: { color: GREY } }, { text: "   ·   " + v.dur, options: { color: HEX.mute } }],
        { x, y: 3.78 + vh, w, h: 0.3, fontSize: 10.5, margin: 0, isTextBox: true });
    }
    note("Demo video links: add hosted links (SharePoint, unlisted YouTube or Vimeo) for readers outside PowerPoint. The new demo was trimmed to remove its opening and closing title cards.");
    s.addText("All three videos play inside this deck in slideshow mode. The demos use fictional firms (Lira Compliance, Taxpost Advisory) and specimen IRAS letters.", { x: MX, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // ---- Configure with Lira: the eight steps
  {
    const s = content("03  Functional  ·  Configure with Lira", "A process starts as a plain-English description: Lira turns it into a tested, approved workflow in eight visible steps", "Ease of configuration", "D");
    shot(s, "v3_describe.jpg", MX, 1.72, 6.3, [[0.85, 0.42], [0.86, 0.57], [0.85, 0.71]], 480 / 848);
    const steps = [
      ["1", "Brief", "What you want, in your words"], ["2", "Questions", "Lira asks what the description misses"],
      ["3", "Proposal", "The whole flow on one screen"], ["4", "Agents", "Which agents help, and what each does"],
      ["5", "Inspect", "Every step, owner and timeline"], ["6", "Versions", "Each change is a new version"],
      ["7", "Sandbox", "Tested with scenarios, no real data"], ["8", "Go live", "Approved by the department head"],
    ];
    steps.forEach((st, i) => {
      const y = 1.72 + i * 0.5;
      s.addText(st[0], { shape: pres.shapes.OVAL, x: 7.25, y: y + 0.04, w: 0.36, h: 0.36, fill: { color: i === 7 ? GREEN : BLUE }, line: { color: WHITE }, color: WHITE, fontSize: 11, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
      s.addText([{ text: st[1] + "  ", options: { bold: true, color: INK } }, { text: st[2], options: { color: GREY } }], { x: 7.75, y, w: 5.0, h: 0.44, fontSize: 12, margin: 0, valign: "middle", isTextBox: true });
    });
    s.addText([
      { text: "In the demo  ", options: { bold: true, color: INK } },
      { text: "①  Priya Nair, head of Tax Operations, writes how IRAS letters should be handled  ②  …and picks the department that owns the process  ③  Common processes can also start from the process gallery", options: { color: GREY } },
    ], { x: MX, y: 5.45, w: 6.3, h: 0.9, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText("No connectors or integrations are needed to start: Lira asks for them when the flow needs them.", { x: 7.25, y: 5.85, w: 5.5, h: 0.5, fontSize: 11.5, bold: true, color: DEEP, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  Configure with Lira", "Lira asks only what the description doesn’t answer, then shows the whole process with a lane for each party", "Workflow configuration", "D");
    shot(s, "v3_questions.jpg", MX, 1.72, 5.9, [[0.3, 0.3], [0.3, 0.6]], 480 / 848);
    shot(s, "v3_proposal.jpg", MX + 6.2, 1.72, 5.9, [[0.5, 0.33], [0.24, 0.62], [0.68, 0.62]], 480 / 848);
    s.addText([
      { text: "Questions  ", options: { bold: true, color: INK } },
      { text: "①  Who is told when a step is overdue, and how (email, Teams or in-app)  ②  How client approval is collected and where letters are filed in SharePoint. Each answer can be a suggested option or free text.", options: { color: GREY } },
    ], { x: MX, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Proposal  ", options: { bold: true, color: INK } },
      { text: "①  Deadline fit (10 days end to end), approvals and framework checks  ②  Lanes for the manager, engagement team, engagement leader, agents and Tax Operations  ③  Click any step to see what it does, who owns it and its timeline", options: { color: GREY } },
    ], { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  Configure with Lira", "Changes are asked for in plain words; each one is a new version that can be compared with the last or rolled back", "Change control and versioning", "D");
    shot(s, "v3_iterate.jpg", MX, 1.72, 5.9, [[0.2, 0.42], [0.7, 0.3], [0.7, 0.62]], 480 / 848);
    shot(s, "v3_agents.jpg", MX + 6.2, 1.72, 5.9, [[0.3, 0.22], [0.75, 0.22], [0.3, 0.55]], 480 / 848);
    s.addText([
      { text: "Iterate  ", options: { bold: true, color: INK } },
      { text: "①  Priya asks for fields the intake agent should read and for late steps to escalate to the engagement leader  ②  Lira makes version 2 and lists what changed  ③  Each version can be compared with the one before, or rolled back", options: { color: GREY } },
    ], { x: MX, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Agents  ", options: { bold: true, color: INK } },
      { text: "①  An intake agent reads, classifies, matches, files and routes each letter  ②  A drafting agent writes the first draft of the response  ③  Each agent’s job, autonomy, steps and touchpoints are spelt out before anything is built", options: { color: GREY } },
    ], { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  Test and release", "Nothing reaches real people untested or unapproved: sandbox scenarios first, then the department head approves the release", "Maker-checker and safe deployment", "D");
    shot(s, "v3_sandbox.jpg", MX, 1.72, 5.9, [[0.3, 0.2], [0.45, 0.42]], 480 / 848);
    shot(s, "v3_approve.jpg", MX + 6.2, 1.72, 5.9, [[0.8, 0.27], [0.8, 0.48], [0.95, 0.96]], 480 / 848);
    s.addText([
      { text: "Sandbox  ", options: { bold: true, color: INK } },
      { text: "①  Each version is tested with scenarios built from PwC’s own documents: routes, owners and timelines  ②  In the demo, 7 of 7 scenarios passed before release was requested", options: { color: GREY } },
    ], { x: MX, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Governance  ", options: { bold: true, color: INK } },
      { text: "①  Daniel Wong, who approves releases for Tax Operations, sees exactly what goes live: steps, agents, sandbox result  ②  …and the checks still open  ③  He approves, or rejects with a reason. Only then are the agents switched on", options: { color: GREY } },
    ], { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  Agent Studio", "Every agent’s playbook, trigger and schedule can be read and changed in Agent Studio, and every run is logged", "Agents and scheduling", "D");
    shot(s, "v3_playbook.jpg", MX, 1.72, 5.9, [[0.35, 0.26], [0.42, 0.55]], 480 / 848);
    shot(s, "v3_runs.jpg", MX + 6.2, 1.72, 5.9, [[0.5, 0.32], [0.7, 0.55]], 480 / 848);
    s.addText([
      { text: "Playbook  ", options: { bold: true, color: INK } },
      { text: "①  The intake agent’s steps, in order: read the letter, work out its type, summary and reply-by date, find the client, open the case, file the letter in SharePoint, email the team  ②  The central IRAS mailbox is its trigger", options: { color: GREY } },
    ], { x: MX, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Runs  ", options: { bold: true, color: INK } },
      { text: "①  Each letter is one run: what the agent read and what it did  ②  Schedules (for example every 15 minutes, or continuous in office hours) are set on the agent, not in code", options: { color: GREY } },
    ], { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  From mailbox to case", "Each letter is read, classified, matched to its client, filed in SharePoint and opened as a case with its team", "Letter intake and classification", "D");
    shot(s, "v3_mailbox.jpg", MX, 1.72, 3.93, [[0.45, 0.2]], 480 / 848);
    shot(s, "v3_cases.jpg", MX + 4.1, 1.72, 3.93, [[0.62, 0.32]], 480 / 848);
    shot(s, "v3_case.jpg", MX + 8.2, 1.72, 3.93, [[0.35, 0.45]], 480 / 848);
    const cap = [
      ["Three letters arrive", "A Certificate of Residence query, a Notice of Assessment and a Stamp Duty letter reach the central mailbox."],
      ["Each becomes a case", "With its client, type, reply-by date and owner. A letter whose type is not configured is marked Other."],
      ["Everything in one record", "The agent’s summary, what IRAS asks for, the IRAS reference, the team, and the original letter attached."],
    ];
    cap.forEach((c, i) => s.addText([{ text: c[0], options: { bold: true, color: INK, breakLine: true } }, { text: c[1], options: { color: GREY } }],
      { x: MX + i * 4.1, y: 4.1, w: 3.93, h: 1.1, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true }));
    shot(s, "v3_sharepoint.jpg", MX, 5.25, 2.4, [], 480 / 848);
    shot(s, "v3_mgrmail.jpg", MX + 2.6, 5.25, 2.4, [], 480 / 848);
    s.addText([{ text: "Filed and announced  ", options: { bold: true, color: INK } }, { text: "The letter is filed in the client’s SharePoint folder, named by its date and type, and the manager gets an email with the summary and a link to the case, copied to the engagement leader and team.", options: { color: GREY } }],
      { x: MX + 5.25, y: 5.3, w: 6.8, h: 1.2, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("03  Functional  ·  Draft, sign-off and send", "The team checks the draft, the engagement leader signs it off as a PDF, and the client receives it, with reminders and escalation on every step", "Drafting, approvals and SLAs", "D");
    shot(s, "v3_draft.jpg", MX, 1.72, 3.93, [[0.45, 0.45]], 480 / 848);
    shot(s, "v3_signoff.jpg", MX + 4.1, 1.72, 3.93, [[0.5, 0.88]], 480 / 848);
    shot(s, "v3_escalate.jpg", MX + 8.2, 1.72, 3.93, [[0.5, 0.25]], 480 / 848);
    const cap = [
      ["Draft", "The drafting agent writes from the letter and summary. Anything only the client knows is marked “to confirm with the client”."],
      ["Sign-off and send", "The engagement leader signs off; the signed response is attached as a PDF. He sees the email and attachment before it goes to the client."],
      ["Reminders and escalation", "A letter waiting a day and a half for review escalated to the engagement leader; a nearly due draft sent a reminder. All in the case history."],
    ];
    cap.forEach((c, i) => s.addText([{ text: c[0], options: { bold: true, color: INK, breakLine: true } }, { text: c[1], options: { color: GREY } }],
      { x: MX + i * 4.1, y: 4.1, w: 3.93, h: 1.2, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true }));
    s.addText([{ text: "Client approval is configurable  ", options: { bold: true, color: INK } }, { text: "This demo emails the signed response to the client contact. The earlier demos collect the client’s approval on a private page, with change requests. Teams is a third option.", options: { color: GREY } }],
      { x: MX, y: 5.3, w: CW, h: 0.5, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    await disclaimer(s, MX, 5.9, CW, 0.82);
  }

  // Org set-up: departments + users
  {
    const s = content("03  Functional  ·  Organisation set-up", "Departments scope who sees which work, agents and records, before a single letter arrives", "User hierarchy and Chinese walls", "D");
    shot(s, "v1_dept.jpg", MX, 1.75, 5.9, [[0.25, 0.27], [0.88, 0.27], [0.85, 0.47]]);
    shot(s, "v1_users.jpg", MX + 6.2, 1.75, 5.9, [[0.36, 0.33], [0.46, 0.55], [0.88, 0.44]]);
    s.addText([
      { text: "Departments  ", options: { bold: true, color: INK } },
      { text: "①  Each department (Tax Operations, Corporate Tax, International Tax, Quality and Risk) has its own agents, workflows, approvers and budget  ②  Totals across the firm (3 to 30 departments)  ③  Departments can be added from templates or created as custom departments", options: { color: GREY } },
    ], { x: MX, y: 5.2, w: 5.9, h: 1.5, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([
      { text: "Users  ", options: { bold: true, color: INK } },
      { text: "①  Each user has one access role (Company Admin, Department Head, Manager, Viewer)  ②  …and is scoped to the departments they work in, which is the first Chinese wall  ③  New people are invited by email, default to Viewer and set their own password", options: { color: GREY } },
    ], { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.5, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  // RBAC layers
  {
    const s = content("03  Functional  ·  Roles and access", "Access is controlled in three layers, so every person sees and does only what their role allows", "RBAC and permissions", "D");
    const layers = [
      ["1", "Department scope", "Which part of the firm", "Users, agents, workflows and records belong to departments. A user sees nothing outside their departments unless they are granted “sees all departments”."],
      ["2", "Access role", "What they can do in the platform", "Company Admin, Department Head, Manager and Viewer decide who can configure, administer, work on or only read records."],
      ["3", "Staff role on the client", "What they own on each engagement", "Engagement leader, manager, senior, associate or tax admin, set per client. Workflow stages are owned by these roles, so tasks route to the right person automatically."],
    ];
    layers.forEach((l, i) => {
      const y = 1.78 + i * 1.12;
      s.addText(l[0], { shape: pres.shapes.OVAL, x: MX, y: y + 0.12, w: 0.6, h: 0.6, fill: { color: i === 2 ? BLUE : INK }, line: { color: WHITE }, color: WHITE, fontSize: 18, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
      s.addText([{ text: l[1] + "  ", options: { bold: true, fontSize: 15, color: INK } }, { text: l[2], options: { fontSize: 12, color: BLUE, bold: true, breakLine: true } }, { text: l[3], options: { fontSize: 12, color: GREY } }],
        { x: MX + 0.8, y, w: 5.0, h: 1.02, margin: 0, valign: "top", isTextBox: true });
    });
    s.addText("Owner rule as configured in the demo: “The owner is worked out from the record each time, so a team change moves the task.”", { shape: pres.shapes.RECTANGLE, x: MX, y: 5.25, w: 5.8, h: 0.75, fill: { color: TINT }, line: { color: TINT }, fontSize: 12, italic: true, color: DEEP, margin: 10, valign: "middle", isTextBox: true });
    shot(s, "v1_roles.jpg", 6.75, 1.78, 5.95, [[0.374, 0.19], [0.62, 0.316], [0.586, 0.361], [0.894, 0.278]]);
    s.addText("①  Builder → Staff roles   ②  Roles a person can hold on a client   ③  Ticked per person; people pickers on a client offer only matching staff   ④  New roles added without code, e.g. Reviewer or Quality partner",
      { x: 6.75, y: 5.25, w: 5.95, h: 0.95, fontSize: 11.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
  }

  // RBAC matrix
  {
    const s = content("03  Functional  ·  Roles and access", "Proposed permission matrix for PwC: every role is configurable and every action is logged", "Permissions per role", "P");
    const Y = "●", P = "◐", N = "–";
    const cols = ["Capability", "Company admin", "Dept head", "Engagement leader", "Manager", "Senior", "Associate", "Tax Ops / admin", "Viewer", "Client contact"];
    const rows = [
      ["Configure workflows, rules, agents, connectors", Y, P, N, N, N, N, N, N, N],
      ["Manage users, access roles and departments", Y, P, N, N, N, N, N, N, N],
      ["Onboard clients and assign engagement teams", Y, Y, P, N, N, N, Y, N, N],
      ["View letters and records", Y, P, P, P, P, P, P, P, "Own letter"],
      ["Match unmatched letters to a client (Stage 1)", N, N, N, N, N, N, Y, N, N],
      ["Draft and edit the reply (Stage 2)", N, N, N, Y, Y, Y, N, N, N],
      ["Review and sign off (Stage 3)", N, N, Y, N, N, N, N, N, N],
      ["Optional department-head approval (Stage 3b)", N, Y, N, N, N, N, N, N, N],
      ["Chase client approval / submit to IRAS (Stages 4–5)", N, N, N, Y, Y, N, N, N, N],
      ["Approve or request changes", N, N, N, N, N, N, N, N, Y],
      ["Send back, redirect or reassign work", Y, Y, Y, P, P, N, P, N, N],
      ["View history and audit; export", Y, Y, P, P, P, P, P, N, N],
    ];
    const cw = [3.65, 0.94, 0.86, 1.04, 0.86, 0.8, 0.9, 0.98, 0.75, 1.35];
    table(s, [cols, ...rows], MX, 1.72, CW, cw, { fs: 10.5, center: true, rowH: 0.34 });
    s.addText("●  allowed     ◐  within own department or assigned clients     –  not allowed", { x: MX, y: 6.25, w: 7.5, h: 0.3, fontSize: 10.5, color: GREY, margin: 0, isTextBox: true });
    s.addText("Roles and permissions are as shown in the demo; this matrix is our proposed PwC set-up, finalised in discovery.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    note("Permission matrix: validate role names and permissions with PwC; confirm department-head scoped configuration and audit export permissions.");
  }

  // Personas
  {
    const s = content("03  Functional  ·  Who does what", "Who does what: the people in the flow, and what each of them sees and does", "Persona clarity: who plays which role");
    const ps = [
      ["LuInbox", "Tax Operations", "Shared team", "Matches letters the agent could not match (Stage 1). Watches failed agent runs. Gets the daily deadline list.", "D"],
      ["LuPenTool", "Preparer", "Associate or senior · e.g. Shreya Menon, Nurul Huda", "Fills the client’s facts into the draft, attaches evidence and submits it for review (Stage 2).", "D"],
      ["LuBriefcase", "Manager", "e.g. Jasmine Goh", "Owns the draft, chases client approval (Stage 4) and submits to IRAS (Stage 5). Gets reminders first.", "D"],
      ["LuBadgeCheck", "Engagement leader", "e.g. Andrew Tan", "Reviews and signs off, or sends back with a reason (Stage 3). The signed PDF is issued in their name.", "D"],
      ["LuCrown", "Department head", "Optional approver", "Optional approval for high-value or sensitive letters (Stage 3b). Sees dashboards, receives escalations and reassigns work.", "P"],
      ["LuScale", "Quality and Risk", "Independent reviewer", "Read access to history and audit exports. Samples AI drafts against final replies and approves rule and YA changes.", "X"],
      ["LuUserCog", "Company admin", "Practice operations or IT", "Configures departments, users, workflows, rules, agents and connectors. Every change is versioned.", "D"],
      ["LuFileCheck", "Client approver", "CFO or finance director", "No account. Opens a private link, reads the signed reply, approves or asks for changes with a comment.", "D"],
    ];
    for (let i = 0; i < ps.length; i++) {
      const c = i % 4, r = Math.floor(i / 4);
      const x = MX + c * 3.07, y = 1.72 + r * 2.45, w = 2.92, h = 2.3;
      await card(s, x, y, w, h, { icon: ps[i][0], title: ps[i][1], fs: 10.5, tfs: 13.5 });
      s.addText(ps[i][2], { x: x + 0.88, y: y + 0.27, w: w - 1.0, h: 0.45, fontSize: 9.5, color: BLUE, bold: true, margin: 0, valign: "middle", isTextBox: true });
      s.addText(ps[i][3], { x: x + 0.24, y: y + 1.18, w: w - 0.44, h: 0.8, fontSize: 10.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
      level(s, x + w - lvW(ps[i][4]) - 0.12, y + h - 0.32, ps[i][4], ps[i][4] === "X" ? "Quality and Risk responsibilities (sampling AI drafts, approving rule/YA changes) are proposed; confirm with PwC in discovery." : null);
    }
    s.addText("Names are the demo’s fictional team for Harbourline Logistics. In the card titles, staff roles come from the client record, so each person’s tasks follow them from client to client.", { x: MX, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Client onboarding
  {
    const s = content("03  Functional  ·  Client onboarding", "A client record links the UEN, the engagement team and the client’s approvers, so letters route themselves", "Client access and sign-off", "D");
    shot(s, "v1_client.jpg", MX, 1.75, 7.4, [[0.86, 0.22], [0.45, 0.32], [0.45, 0.48]]);
    callouts(s, [
      ["UEN is the matching key", "The intake agent matches every IRAS letter to the client by tax reference (UEN). Letters with no match go to Tax Operations (Stage 1)."],
      ["Industry, year end and services", "Captured once and reused in summaries, drafts and reports"],
      ["Engagement team by staff role", "Engagement leader, manager, senior and associate. The team is told about every letter, and each person owns the steps for their role."],
      ["Client approvers as contacts", "The client’s finance director or CFO is added as a contact. Approval requests go to them by email, and they need no account."],
    ], 8.3, 1.75, 4.43, { rowH: 1.02, fs: 12.5 });
  }

  // Mailbox intake: frequency, keywords, mailbox
  {
    const s = content("03  Functional  ·  Letter intake", "The intake agent reads PwC’s own correspondence mailbox as mail arrives, and picks up only what the rules say is an IRAS letter", "Agent frequency, keywords and mailbox");
    const D = { text: "Demonstrated", options: { color: GREEN, bold: true } };
    const P = { text: "Platform capability", options: { color: BLUE, bold: true } };
    const X = { text: "Proposed approach", options: { color: "B98900", bold: true } };
    const rows = [
      ["Question", "How it works", "Level"],
      ["Whose mailbox does it read?", "PwC’s own shared correspondence mailbox (in the demo, the firm’s “IRAS mailbox”), connected once by an administrator. Personal mailboxes are never connected.", D],
      ["How often does it check?", "It is event-driven: the “incoming email” trigger starts the agent when a letter lands, so there is no polling delay. A schedule can be added instead or as well, e.g. every 15 minutes in business hours plus a nightly sweep.", D],
      ["What does it pick up?", "Rule T1 “Pick up every IRAS letter”. Filters are configurable: sender domain (iras.gov.sg), subject keywords (e.g. General Tax Query, Notice of Assessment), reference patterns such as CIT/Q/… and a PDF attachment.", P],
      ["What does it extract?", "Letter type, IRAS reference, UEN, the questions asked and the reply-by date, then matches the client and team.", D],
      ["What if it is unsure?", "Mail that looks like IRAS but fails a check goes to the Tax Operations queue with the reason. Other mail is left untouched.", X],
      ["Letters by post or myTax Portal?", "Scanned post is dropped in a watched folder or forwarded to the mailbox; a myTax Portal notice prompts a person to download the letter into the record.", X],
    ];
    table(s, rows, MX, 1.72, 7.75, [2.0, 4.35, 1.4], { fs: 10.5, rowH: 0.62 });
    shot(s, "v1_mail.jpg", 8.65, 1.75, 4.08, [[0.16, 0.12], [0.55, 0.16], [0.3, 0.52]]);
    callouts(s, [
      ["Arrives in the firm’s mailbox", "From IRAS to PwC’s central correspondence address"],
      ["Subject and reference", "Used by the pick-up rule"],
      ["PDF attachment", "Read by the intake agent"],
    ], 8.65, 4.25, 4.08, { rowH: 0.58, gap: 0.06, fs: 11.5 });
    note("Intake: confirm keyword/sender filter configuration, schedule option alongside the email trigger, the low-confidence queue, and post/myTax Portal handling in discovery.");
  }

  // Workflow designer
  {
    const s = content("03  Functional  ·  Workflow configuration", "Each stage is configured in a form: owner, actions, send-back target, SLA and milestones", "How the workflow is configured", "D");
    shot(s, "v1_approvalcfg.jpg", MX, 1.75, 7.4, [[0.62, 0.45], [0.85, 0.165], [0.86, 0.295], [0.88, 0.375], [0.88, 0.42], [0.88, 0.49], [0.88, 0.62]]);
    callouts(s, [
      ["Stage on the canvas", "Five stages for IRAS letter response v2"],
      ["Owner by role", "“Any of the Manager, Senior”, resolved from the client record"],
      ["Allowed actions", "Submit, approve, send back, redirect"],
      ["Send-back target", "Where the letter returns, e.g. Draft the reply"],
      ["SLA in days", "Drives reminders and escalation"],
      ["Milestones", "Stamped on entry and completion"],
      ["Also runs", "Automations, e.g. email the client a private approval link"],
    ], 8.3, 1.75, 4.43, { rowH: 0.56, gap: 0.08, fs: 12 });
  }

  // Approval / escalation matrix
  {
    const s = content("03  Functional  ·  Approvals and escalation", "Approval and escalation matrix: who owns each stage, what they can do and when it escalates", "Approval and escalation matrix");
    const rows = [
      ["Stage", "Owner (role)", "Actions", "SLA", "On SLA breach (proposed)"],
      ["1  Match the client (only if no UEN match)", "Tax Operations group", "Submit · redirect", "1 day", "Remind Tax Ops → escalate to Tax Ops lead"],
      ["2  Draft the reply", "Manager, senior or associate", "Submit · redirect", "5 days", "Remind preparer → escalate to manager"],
      ["3  Review and sign-off", "Engagement leader", "Approve · send back · redirect", "2 days", "Remind EL → escalate to department head"],
      [{ text: "3b  Department-head approval (optional)", options: { color: DEEP, bold: true } }, "Department head", "Approve · send back", "[ ] days", "Added by rule, e.g. amount above a threshold or a sensitive client"],
      ["4  Client approval", "Manager or senior (chases the client)", "Approve · send back (client)", "3 days", "Auto-reminder to client → alert manager and EL"],
      ["5  Submission to IRAS", "Manager or senior", "Submit · send back", "2 days", "Escalate to EL; submission needs date and reference"],
    ];
    table(s, rows, MX, 1.72, CW, [3.2, 2.45, 2.15, 0.85, 3.48], { fs: 10.5, rowH: 0.4 });
    // deadline watch
    await card(s, MX, 4.75, 6.0, 1.75, { icon: "LuCalendarClock", iconInline: true, title: "IRAS deadline watch (rule T7, live in the demo)", fs: 12,
      body: "Every working day at 08:30, the Deadline Watch Agent looks at any reply due within 7 days or already overdue. It reminds each manager, escalates overdue letters to the engagement leader and sends Tax Operations the full list." });
    await card(s, MX + 6.13, 4.75, 6.0, 1.75, { icon: "LuArrowRightLeft", iconInline: true, title: "Tiered escalation ladder for PwC", fs: 12,
      body: "T-7 days: preparer and manager.  T-3 days: engagement leader.  Overdue: department head and Quality and Risk. Thresholds, recipients and channels (email, in-app, Teams) are configuration.", level: ["P", "Tiered escalation ladder and stage-SLA breach actions: confirm multi-tier escalation and Teams channel support in discovery."] });
    level(s, MX, 6.6, "P", "Optional department-head approval stage (3b) triggered by rule; Varun mentioned department-head approval on the call, demos show EL sign-off only.");
    s.addText("Stage 3b and the breach column: our proposed PwC set-up, configured in discovery. Stages 1–5 owners, actions and SLA days are as configured in the demo.", { x: MX + lvW("P") + 0.12, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Rules
  {
    const s = content("03  Functional  ·  Business rules", "Business rules are written in plain language, so tax and operations teams can read and change them", "Configurable without coding", "D");
    shot(s, "v1_rules.jpg", MX, 1.75, 7.4, [[0.24, 0.43], [0.38, 0.43], [0.53, 0.43], [0.7, 0.61], [0.88, 0.68], [0.24, 0.79]], 480 / 848);
    callouts(s, [
      ["Named rule", "T1–T8, e.g. “Pick up every IRAS letter”"],
      ["When", "The event: a letter arrives, a sign-off, a schedule"],
      ["If", "Condition, e.g. no client has the tax reference"],
      ["Then", "What happens, e.g. signed PDF created and filed"],
      ["Set up in", "Links each rule to the stage or agent that runs it"],
      ["Schedules", "T7 deadline reminders, daily at 08:30"],
    ], 8.3, 1.75, 4.43, { rowH: 0.62, gap: 0.1, fs: 12 });
    s.addText("Every time a rule fires, it is written to the record history as “Rule Rn”.", { x: MX, y: 6.25, w: 7.4, h: 0.3, fontSize: 11.5, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Version history
  {
    const s = content("03  Functional  ·  Change control", "Every change is published as a new version. Letters already under way keep the version they started on", "Version history and past audits stay as they are", "D");
    shot(s, "v1_versions.jpg", MX, 1.75, 7.4, [[0.92, 0.35], [0.45, 0.47], [0.25, 0.67], [0.25, 0.725], [0.93, 0.725], [0.55, 0.77]]);
    callouts(s, [
      ["Edit as new version", "The live workflow is never edited in place"],
      ["Draft the change", "Stages, owners, SLAs and rules"],
      ["Publish v2", "Affects new records only"],
      ["v1 retired, not deleted", "The 9 records on v1 finish on v1"],
      ["Roll back", "Makes a draft copy of an older version"],
      ["Dev → Test → Prod", "Changes are promoted through environments"],
    ], 8.3, 1.75, 4.43, { rowH: 0.62, gap: 0.1, fs: 12 });
    s.addText("Result: past letters, approvals and audits stay exactly as they were, even after the process changes.", { x: MX, y: 6.25, w: 7.4, h: 0.3, fontSize: 11.5, bold: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Handling future change
  {
    const s = content("03  Functional  ·  Year-on-year change", "When tax law, YA computations, roles or permissions change, PwC changes configuration, not code", "Amendments without re-investment");
    const rows = [
      ["What changes", "Where it is changed", "Who changes it", "Effect on work in progress and history"],
      ["New tax amendment or YA computation (rates, thresholds, capital allowance rules)", "Year-of-Assessment parameter tables and agent knowledge, effective-dated", "Tax admin, approved by Quality and Risk", { text: "Letters are computed with the parameters of their YA. Earlier YAs keep theirs." }],
      ["New or changed approval step (e.g. second reviewer for high-value queries)", "Workflow designer → new version", "Company admin or department head", "New letters follow v3. In-flight letters finish on their version."],
      ["Role or permission change (promotion, new role, revised rights)", "Users, access roles, Staff roles", "Company admin", "Immediate. Open tasks re-route, because the owner is resolved from the record each time."],
      ["Team change on a client (joiner, leaver, rotation)", "Client record → engagement team", "Department head or EL", "Open tasks move to the new owner. History keeps who acted at the time."],
      ["New letter type or form (e.g. GST, withholding tax, objection)", "New record type from a template; Data designer fields", "Company admin", "Separate workflow version; existing letter types are unaffected."],
      ["New rule, reminder or escalation", "Rules tab", "Company admin or department head", "Logged as a configuration change; fires as “Rule Rn” on records."],
    ];
    table(s, rows, MX, 1.72, CW, [3.55, 3.1, 2.15, 3.33], { fs: 10.5, rowH: 0.56 });
    level(s, MX, 6.15, "X", "YA-keyed, effective-dated tax parameter tables are our proposed design; the demo shows versioned workflows, rules and agent knowledge but not a parameter table.");
    s.addText("applies to the YA parameter tables (row 1). Every row is a configuration change with its own version, approver and audit entry; no code change is needed.", { x: MX + 1.65, y: 6.13, w: 10.45, h: 0.3, fontSize: 11, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Other letter types
  {
    const s = content("03  Functional  ·  Letter types", "The same platform handles other IRAS correspondence: each type is a template, a workflow version and a playbook", "Multiple letter and notice types", "P");
    const rows = [
      ["Letter or notice type", "What changes from the CIT query flow", "Typical extra step"],
      ["Corporate income tax general query (CITQ)", "Configured and shown in both demos", "None"],
      ["Notice of Assessment and objection", "Objection deadline, computation review against the Form C", "Tax computation check by a senior"],
      ["GST queries and GST audits", "GST registration number as the matching key; GST team routing", "GST specialist review"],
      ["Withholding tax queries", "Payee and payment details captured; WHT team routing", "Payment schedule attached"],
      ["IRAS review or audit letters", "Longer SLAs; document request list; partner involvement", "Department-head approval (3b)"],
      ["Penalty, remission and refund letters", "Amount and penalty type captured; client decision needed", "Client decision before reply"],
      ["Client document requests (outbound)", "The team asks the client for invoices or schedules through the private page", "Client upload and acknowledgement"],
    ];
    table(s, rows, MX, 1.72, CW, [3.7, 5.4, 3.03], { fs: 11, rowH: 0.48 });
    s.addText([{ text: "How a new type is added  ", options: { bold: true, color: INK } }, { text: "Company admin creates the record type from a template and adds fields in the Data designer, copies the workflow as a new version, and gives the intake agent the new classification and playbook. Existing types are unaffected.", options: { color: GREY } }],
      { x: MX, y: 5.75, w: 9.8, h: 0.75, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    level(s, W - MX - lvW("X"), 5.8, "X", "Client document requests through the private page (client upload) are a proposed approach; confirm in discovery.");
    s.addText("for client document requests", { x: W - MX - 2.4, y: 6.08, w: 2.4, h: 0.25, fontSize: 9.5, color: GREY, align: "right", margin: 0, isTextBox: true });
  }

  // Agents – Studio
  {
    const s = content("03  Functional  ·  Agents", "Each agent is configured in Agent Studio: persona, playbook, triggers, tools and autonomy", "How agents are configured", "D");
    shot(s, "v1_playbook.jpg", MX, 1.75, 7.4, [[0.2, 0.3], [0.55, 0.31], [0.55, 0.39], [0.4, 0.49], [0.45, 0.66], [0.82, 0.71], [0.88, 0.52]]);
    callouts(s, [
      ["Agents in the firm", "IRAS Letter Intake, DMS Filing and Deadline Watch, each scoped to a department"],
      ["Configuration tabs", "Identity, playbook, triggers, email, data, tools, runs, personality, knowledge, memory"],
      ["Exact where it must be", "“Reports and counts are exact queries; AI is used only where a step asks for it.”"],
      ["Inputs", "e.g. the IRAS letter PDF"],
      ["Ordered steps", "Read → classify and summarise → find client and team → draft"],
      ["AI steps are labelled", "“Ask AI” steps sit beside deterministic ones such as “Find a record”"],
      ["Values you can use", "Step outputs passed to later steps"],
    ], 8.3, 1.75, 4.43, { rowH: 0.56, gap: 0.08, fs: 11.5 });
  }

  // Agent identity + runs
  {
    const s = content("03  Functional  ·  Agents", "Agents have a role, an autonomy level and a run log, so every action can be traced", "How agents assist humans", "D");
    shot(s, "v1_agentid.jpg", MX, 1.75, 5.9, [[0.65, 0.43], [0.38, 0.67], [0.82, 0.67]]);
    shot(s, "v1_runs.jpg", MX + 6.2, 1.75, 5.9, [[0.25, 0.395], [0.5, 0.66], [0.5, 0.82]]);
    s.addText([{ text: "DMS Filing Agent  ", options: { bold: true, color: INK } },
      { text: "①  Name, role and description: “When an engagement leader signs off a reply, saves the signed PDF in the DMS”  ②  Status: live, draft or paused  ③  Autonomy: autonomous, supervised or approval-gated", options: { color: GREY } }],
      { x: MX, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([{ text: "Run log  ", options: { bold: true, color: INK } },
      { text: "①  Every run is counted: done, failed, waiting  ②  Each run shows what the agent found: letter type, client, due date and summary  ③  …and where it filed the original in the DMS. Failed runs are visible to Tax Operations for follow-up.", options: { color: GREY } }],
      { x: MX + 6.2, y: 5.2, w: 5.9, h: 1.4, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  // How agents collaborate
  {
    const s = content("03  Functional  ·  Agent orchestration", "Agents hand work to each other through events on the record, and every hand-off is a logged step", "How agents call each other");
    const nodes = [
      { x: MX, t: "Central IRAS mailbox", s: "Incoming email event", ic: "LuMail", f: TINT },
      { x: MX + 2.5, t: "Intake Agent", s: "Reads, classifies, matches, drafts; creates the letter record", ic: "LuBot", f: BLUE },
      { x: MX + 5.0, t: "Workflow and rules", s: "Stage entered; owners notified; milestones stamped", ic: "LuWorkflow", f: INK },
      { x: MX + 7.5, t: "DMS Filing Agent", s: "Triggered by the record event “reply signed off”", ic: "LuFolderSync", f: BLUE },
      { x: MX + 10.0, t: "Deadline Watch Agent", s: "Scheduled 08:30 daily; reads open letters", ic: "LuCalendarClock", f: BLUE },
    ];
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i], y = 1.85, w = 2.13, h = 2.0;
      const dark = n.f !== TINT;
      s.addShape(pres.shapes.RECTANGLE, { x: n.x, y, w, h, fill: { color: n.f }, line: { color: n.f } });
      s.addImage({ data: await icon(n.ic, dark ? HEX.white : HEX.blue), x: n.x + 0.2, y: y + 0.2, w: 0.36, h: 0.36 });
      s.addText([{ text: n.t, options: { bold: true, fontSize: 13.5, color: dark ? WHITE : INK, breakLine: true } }, { text: n.s, options: { fontSize: 11, color: dark ? "DCE6FF" : GREY } }],
        { x: n.x + 0.2, y: y + 0.68, w: w - 0.35, h: 1.25, margin: 0, valign: "top", isTextBox: true });
      if (i < nodes.length - 1) arrow(s, n.x + w + 0.02, y + h / 2, nodes[i + 1].x - 0.02, y + h / 2, HEX.ink, 1.75);
    }
    // trigger types and guardrails
    await card(s, MX, 4.15, 5.95, 2.4, { icon: "LuZap", iconInline: true, title: "Trigger types available to every agent", fs: 12,
      body: ["Schedule (e.g. daily 08:30)", "Incoming email (central mailbox)", "Record event (e.g. stage entered, reply signed off)", "Platform event", "Webhook from another system (upstream applications)"] });
    await card(s, MX + 6.18, 4.15, 5.95, 2.4, { icon: "LuShieldCheck", iconInline: true, title: "Guardrails on hand-offs", fs: 12,
      body: ["Agents act only inside their department scope and tools", "Agents never send anything outside the firm; external sends follow a human sign-off", "Every agent step is written to history with the label AGENT", "Failed runs surface in the run log for a person to resolve"],
      level: ["P", "Direct agent-to-agent invocation (vs. event-driven hand-off) and the full guardrail list to be detailed in the technical section."] });
  }

  // Accuracy / hallucination
  {
    const s = content("03  Functional  ·  Accuracy and human control", "Six controls stop AI output reaching IRAS unless a person has checked and approved it", "Checking AI output is correct, not hallucinated");
    const ctrls = [
      ["LuSearch", "1  Grounded in the source", "The agent works from the IRAS letter itself and the client record. It quotes each IRAS question back in the reply.", ["D"]],
      ["LuListChecks", "2  Placeholders, not guesses", "Where client facts are needed, the draft leaves marked placeholders for the preparer to fill. It does not invent figures.", ["D"]],
      ["LuDatabase", "3  Exact where it must be", "Lookups, counts and reports are exact queries. AI is used only in steps labelled “Ask AI”.", ["D"]],
      ["LuUserCheck", "4  Mandatory human gates", "The preparer completes, the engagement leader signs off and the client approves. None of these can be bypassed by an agent.", ["D"]],
      ["LuFileCheck", "5  Completeness check", "Before sign-off, a check agent compares the draft with every IRAS question and flags unanswered points, missing attachments and figures that differ from the source.", ["P", "Completeness check agent: built in Agent Studio for PwC; not shown in the demo."]],
      ["LuHistory", "6  Traceable and reviewable", "Every agent run, prompt version and output is logged. Quality and Risk can sample-review AI drafts against the final replies.", ["P", "Prompt/model version logging per run and QA sampling (technical architecture: prompts and responses logged with user and agent, kept 90 days)."]],
    ];
    for (let i = 0; i < ctrls.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      await card(s, MX + c * 4.1, 1.72 + r * 2.12, 3.93, 1.98, { icon: ctrls[i][0], iconInline: true, title: ctrls[i][1], body: ctrls[i][2], fs: 11.5, tfs: 13, level: ctrls[i][3] });
    }
    s.addText("In the demo, the agent’s draft carried placeholders such as <IRAS reference> and <date of letter>, which the manager replaced with the client’s facts before review.", { x: MX, y: 6.05, w: CW, h: 0.5, fontSize: 11.5, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Guardrails summary
  {
    const s = content("03  Functional  ·  Guardrails", "Guardrails at every layer: what goes in, what agents may do, what comes out, who sees the data and how it is watched", "Guardrails");
    const g = [
      ["LuFilter", "Input", [["Only approved mailboxes and connectors are read", "D"], ["Sender and format checks before a letter is accepted", "P"], ["Unclear items go to a person, not into a draft", "X"]]],
      ["LuBot", "Agent", [["Each agent has a department scope and a fixed tool list", "D"], ["Autonomy per agent: autonomous, supervised or approval-gated", "D"], ["Agents cannot send anything outside the firm", "D"], ["Agents can be paused at any time", "D"]]],
      ["LuSearchCheck", "Output", [["Grounded in the letter and the client record", "D"], ["Placeholders instead of invented facts", "D"], ["Completeness check before sign-off", "P"], ["Preparer, EL and client gates cannot be skipped", "D"]]],
      ["LuLock", "Data", [["Department and engagement walls", "D"], ["Chat and search only see what the user may see", "P"], ["Private model; PwC data not used to train shared models", "P"], ["Restricted-client lists", "X"]]],
      ["LuActivity", "Oversight", [["Run log for every agent execution", "D"], ["Append-only history and CSV export", "D"], ["Prompt and model versions per run", "P"], ["Quality and Risk sampling of AI drafts", "X"]]],
    ];
    for (let i = 0; i < g.length; i++) {
      const x = MX + i * 2.46, w = 2.33;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w, h: 4.75, fill: { color: TINT }, line: { color: TINT } });
      s.addShape(pres.shapes.OVAL, { x: x + 0.2, y: 1.88, w: 0.5, h: 0.5, fill: { color: BLUE }, line: { color: BLUE } });
      s.addImage({ data: await icon(g[i][0], HEX.white), x: x + 0.32, y: 2.0, w: 0.26, h: 0.26 });
      s.addText(g[i][1], { x: x + 0.82, y: 1.88, w: 1.4, h: 0.5, fontSize: 15, bold: true, color: INK, margin: 0, valign: "middle", isTextBox: true });
      g[i][2].forEach((it, j) => {
        const y = 2.6 + j * 0.95;
        s.addText(it[0], { x: x + 0.18, y, w: w - 0.3, h: 0.56, fontSize: 11, color: INK, margin: 0, valign: "top", isTextBox: true });
        level(s, x + 0.18, y + 0.58, it[1], it[1] === "X" ? "Guardrail (" + g[i][1] + "): " + it[0] : null);
      });
    }
    s.addText("Security controls (encryption, identity, network, model hosting) are covered in section 04.", { x: MX, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Letter workspace / placeholders evidence
  {
    const s = content("03  Functional  ·  The letter workspace", "Preparers work in one record: the agent’s summary, the team, the draft reply and a stamped timeline", "Humans in the loop", "D");
    shot(s, "v1_placeholders.jpg", MX, 1.75, 7.4, [[0.3, 0.3], [0.8, 0.3], [0.42, 0.47], [0.43, 0.7], [0.8, 0.68], [0.3, 0.86]]);
    callouts(s, [
      ["Agent summary", "What IRAS is asking, in plain words"],
      ["What we need to do", "Action list, one item per IRAS question"],
      ["Engagement team", "Filled from the client record"],
      ["Draft reply with placeholders", "The preparer adds the facts"],
      ["Submission fields", "Date and myTax Portal reference, required at Stage 5"],
      ["Timeline", "System dates are locked; manual dates stay editable until the timeline is locked"],
    ], 8.3, 1.75, 4.43, { rowH: 0.62, gap: 0.1, fs: 12 });
  }

  // IRAS letter vs drafted reply
  {
    const s = content("03  Functional  ·  Input and output", "From IRAS letter to signed reply: every question is answered in order, under the IRAS reference", "Show the generated letter", "D");
    const ar = 1060 / 1075, w = 3.75, h = w * ar;
    shot(s, "pdf_iras_c.jpg", MX, 1.75, w, [], ar, "Specimen IRAS letter");
    shot(s, "pdf_reply_c.jpg", MX + 3.98, 1.75, w, [], ar, "Signed reply generated by Lira Unity");
    const mk = (x0, pts) => pts.forEach((p) => marker(s, x0 + p[1] * w, 1.75 + p[2] * h, p[0], 0.3));
    mk(MX, [[1, 0.42, 0.25], [2, 0.05, 0.585], [3, 0.05, 0.665], [4, 0.05, 0.74]]);
    mk(MX + 3.98, [[1, 0.5, 0.255], [2, 0.03, 0.57], [3, 0.03, 0.72], [5, 0.3, 0.885]]);
    s.addText("IRAS letter (input)", { x: MX, y: 1.43, w, h: 0.26, fontSize: 11, bold: true, color: INK, margin: 0, isTextBox: true });
    s.addText("Reply after EL sign-off (output)", { x: MX + 3.98, y: 1.43, w, h: 0.26, fontSize: 11, bold: true, color: INK, margin: 0, isTextBox: true });
    callouts(s, [
      ["Reference and UEN quoted", "Used to match the client; repeated at the top of the reply"],
      ["Question 1 → answer 1", "Each IRAS question is restated, with the answer beneath it"],
      ["Question 2 → answer 2", "Attachments referred to are filed on the record"],
      ["Reply-by date", "4 January 2027 becomes the due date the deadline watch tracks"],
      ["Signed off by the engagement leader", "PDF generated at Stage 3 and filed in the DMS"],
    ], 8.55, 1.5, 4.18, { rowH: 0.6, gap: 0.08, fs: 11.5 });
    s.addText([{ text: "In live use, the team adds the substance  ", options: { bold: true, color: INK } }, { text: "e.g. the cost breakdown and transfer pricing basis, capital allowance computation per vehicle and the attachment list, drawn from the working papers.", options: { color: GREY } }],
      { x: 8.55, y: 4.95, w: 4.18, h: 0.95, fontSize: 11, margin: 0, valign: "top", isTextBox: true });
    await disclaimer(s, MX, 5.62, 7.73, 1.2);
  }

  // Tray, reassignment, leave
  {
    const s = content("03  Functional  ·  Work allocation", "Work can move forward, back or sideways at any stage, and covers absence without losing history", "Leave plan, reassignment, forward and backward moves");
    shot(s, "v1_actionpanel.jpg", MX, 1.75, 6.1, [[0.35, 0.72], [0.24, 0.775], [0.33, 0.775], [0.4, 0.775], [0.3, 0.4]]);
    s.addText("①  Action panel at each stage  ②  Sign off and move forward  ③  Send back to an earlier stage with a comment  ④  Redirect to another owner  ⑤  Every move is logged: who, what, when, by person, rule or agent",
      { x: MX, y: 5.3, w: 6.1, h: 1.0, fontSize: 11.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
    const items = [
      ["LuInbox", "Tray", "My tasks, my group’s tasks and watching. Group tasks can be picked up by anyone with the right role.", ["D"]],
      ["LuShuffle", "Reassign and redirect", "Owners redirect a task. Department heads reassign in bulk. A team change on the client moves open tasks automatically.", ["X", "Bulk reassignment by department head is proposed; redirect and automatic re-routing are shown in the demo."]],
      ["LuUndo2", "Move back or forward", "Send back to any configured target stage with a mandatory reason. Forward moves need the stage’s required fields.", ["D"]],
      ["LuCalendarClock", "Leave plan", "A user marks leave and names a delegate. During the leave, new and open tasks route to the delegate, and the original owner is kept on the record.", ["X", "Out-of-office delegation with date range is proposed; not shown in the demo."]],
    ];
    for (let i = 0; i < items.length; i++) {
      await card(s, 7.0, 1.75 + i * 1.22, 5.73, 1.12, { icon: items[i][0], iconInline: true, title: items[i][1], body: items[i][2], fs: 11, tfs: 12.5, level: items[i][3], levelTop: true });
    }
  }

  // Negative scenarios
  {
    const s = content("03  Functional  ·  Exceptions", "Exception paths are handled by the same rules and gates as the happy path", "Positive and negative scenarios");
    const G = { text: "Demonstrated", options: { color: GREEN, bold: true } };
    const R = { text: "Demonstrated (rule)", options: { color: GREEN, bold: true } };
    const PR = { text: "Proposed approach", options: { color: "B98900", bold: true } };
    const rows = [
      ["Scenario", "How Lira Unity handles it", "Level"],
      ["Client asks for changes", "Back to Draft with the client’s comment shown at the top. EL signs again, the client gets a new link and the old link stops accepting decisions. Both rounds are kept.", G],
      ["No client matches the UEN", "Rule T2: Tax Operations matches the client in Stage 1 before drafting starts", R],
      ["Reply due soon or overdue", "Rule T7: daily reminders to managers, escalation to the EL, full list to Tax Ops", R],
      ["Submission without date or reference", "Rule T6: refused, and the platform says what is missing", R],
      ["EL rejects the draft", "Send back to Draft with a reason. The preparer is notified and the history keeps both versions.", R],
      ["Agent fails or is unsure (low confidence, unreadable PDF)", "Run marked failed or routed to a person with the reason. Nothing is drafted silently.", PR],
      ["Letter misclassified or wrong client", "Preparer corrects the type or client. The record re-routes to the right team and the correction is logged.", PR],
      ["Approver unavailable or wrong contact", "Manager adds or changes the client contact and re-sends. The SLA reminder chases the client.", PR],
      ["Duplicate letter received", "Same IRAS reference detected and linked to the open record for a person to confirm", PR],
    ];
    table(s, rows, MX, 1.72, CW, [3.3, 7.25, 1.58], { fs: 10.5, rowH: 0.46 });
    note("Exception handling for agent failure/low confidence, misclassification, approver change and duplicate detection is proposed; confirm behaviour in discovery.");
    s.addText("“Demonstrated (rule)”: the rule is configured and visible in the demo workflow. Proposed approaches are confirmed in discovery.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Client experience
  {
    const s = content("03  Functional  ·  Client sign-off", "Clients review and approve on a private page made for them, with no account and no email back-and-forth", "Client access, reaction and sign-off", "D");
    shot(s, "v1_clientpage.jpg", MX, 1.75, 4.7, [[0.45, 0.18], [0.5, 0.5], [0.4, 0.83], [0.3, 0.88]]);
    shot(s, "v1_approvallog.jpg", MX + 4.95, 1.75, 3.6, [[0.6, 0.22], [0.3, 0.35]]);
    s.addText("Client view: ①  key facts  ②  the reply  ③  the signed copy  ④  Approve, or ask for changes", { x: MX, y: 4.55, w: 4.7, h: 0.6, fontSize: 11.5, color: GREY, margin: 0, isTextBox: true });
    s.addText("Firm view: ①  stage moves on  ②  approval logged with name and time", { x: MX + 4.95, y: 3.9, w: 3.6, h: 0.6, fontSize: 11.5, color: GREY, margin: 0, isTextBox: true });
    // hardening for PwC
    s.addText("Hardening for PwC", { x: 9.45, y: 1.72, w: 3.3, h: 0.35, fontSize: 14, bold: true, color: INK, margin: 0, isTextBox: true });
    const hard = [
      ["One-time code", "Email or SMS OTP before the page opens"],
      ["Expiring, single-use links", "A link expires after its decision or after N days"],
      ["Client portal option", "Login with SSO or Singpass to see every letter sent to them"],
      ["E-signature", "DocuSign, Adobe Sign or Sign with Singpass"],
      ["Branded sender", "Emails come from a PwC domain"],
    ];
    hard.forEach((h, i) => {
      s.addText([{ text: h[0], options: { bold: true, color: INK, breakLine: true } }, { text: h[1], options: { color: GREY } }],
        { x: 9.45, y: 2.12 + i * 0.72, w: 3.3, h: 0.66, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    });
    level(s, 9.45, 5.8, "X", "Client-access hardening (OTP, link expiry, client portal with SSO/Singpass, e-signature, PwC sender domain) is proposed; demo shows private no-login link with old-link invalidation on revision.");
    await disclaimer(s, MX, 5.72, 8.55, 1.08);
    s.addText("A changed reply always gets a new link, and the earlier link stops accepting a decision (shown in Scenario B).", { x: MX, y: 5.15, w: 8.55, h: 0.45, fontSize: 11.5, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Change-request loop (Scenario B)
  {
    const s = content("03  Functional  ·  Scenario B", "When the client asks for a change, the letter goes back with the comment, and both rounds stay on record", "Request movement backward and forward", "D");
    const w = 3.95;
    shot(s, "v2_comment.jpg", MX, 1.75, w, [[0.37, 0.86]]);
    shot(s, "v2_backdraft.jpg", MX + 4.1, 1.75, w, [[0.2, 0.21], [0.55, 0.32]]);
    shot(s, "v2_rounds.jpg", MX + 8.2, 1.75, w, [[0.35, 0.37], [0.35, 0.41]]);
    const cap = [
      ["Client asks for changes", "①  A comment is required, and it goes straight to the team by email"],
      ["Back in Draft the reply", "①  Stage 1 shows “sent back”  ②  The client’s comment is pinned at the top for the preparer"],
      ["Both rounds kept", "①  Version 1: changes requested, with the comment  ②  Version 2: approved by the client"],
    ];
    cap.forEach((c, i) => s.addText([{ text: c[0], options: { bold: true, color: INK, fontSize: 13, breakLine: true } }, { text: c[1], options: { color: GREY, fontSize: 11.5 } }],
      { x: MX + i * 4.1, y: 4.15, w, h: 0.95, margin: 0, valign: "top", isTextBox: true }));
    await disclaimer(s, MX, 5.92, CW, 0.88);
    // mini flow
    const fl = ["Client comments", "Back to Draft", "Preparer corrects", "EL signs again", "New link; old link void", "Client approves v2"];
    fl.forEach((t, i) => {
      const x = MX + i * 2.05;
      pill(s, t, x, 5.25, 1.85, i === 5 ? GREEN : (i === 0 ? RED : INK), WHITE, 10.5, 0.42);
      if (i < fl.length - 1) arrow(s, x + 1.86, 5.46, x + 2.04, 5.46, HEX.ink, 1.25);
    });
  }

  // Audit trail
  {
    const s = content("03  Functional  ·  Audit trail", "History is append-only: nobody can edit or delete an entry, and the record shows who or what acted", "Audit history remains intact", "D");
    shot(s, "v1_submit.jpg", MX, 1.75, 7.4, [[0.2, 0.53], [0.27, 0.585], [0.9, 0.585], [0.28, 0.75], [0.6, 0.72]]);
    callouts(s, [
      ["History on every letter", "From “Created” to “Submitted to IRAS”"],
      ["Filter and export", "Filter by actor; export to CSV for audit packs"],
      ["Append-only", "“Nobody can edit or delete these entries”"],
      ["Who, labelled", "A named person, CLIENT, AGENT or RULE Rn"],
      ["What changed", "Old → new values, e.g. milestones stamped"],
    ], 8.3, 1.75, 4.43, { rowH: 0.7, gap: 0.12, fs: 12 });
    s.addText("Paired with workflow versioning, this gives PwC evidence of who did what, under which version of the process, for each of the 7 years once migrated.", { x: MX, y: 6.25, w: 7.4, h: 0.5, fontSize: 11.5, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Chinese walls & confidentiality (functional)
  {
    const s = content("03  Functional  ·  Confidentiality", "Chinese walls are enforced in the data, the workflow and the AI, not only in the user interface", "Chinese walls and data confidentiality");
    const rings = [
      ["LuBuilding2", "Department walls", "Users, agents, workflows and records are scoped to departments", ["D"]],
      ["LuUsers", "Engagement walls", "Only the client’s engagement team, and approved reviewers, can open its letters", ["P", "Engagement-level visibility (team-only access to a client's letters) to be configured and confirmed in discovery."]],
      ["LuLock", "Restricted clients and insider lists", "Named clients or matters can be walled off, even within a department. Access requests are logged and approved.", ["X", "Restricted-client/insider list walls inside a department are proposed; confirm platform support."]],
      ["LuBrainCircuit", "Access-aware AI", "Search, chat and agents retrieve only documents the requester is entitled to see. Retrieval is logged with permission provenance.", ["P", "Retrieval within permissions uses PostgreSQL row-level security (technical architecture); confirm per-engagement filtering in discovery."]],
      ["LuServer", "Private model", "The Lira LLM runs privately (on-prem, VPC or hybrid). Client data is not used to train shared models.", ["P", "Private model in PwC’s network per the technical architecture; confirm the no-training statement wording."]],
    ];
    for (let i = 0; i < rings.length; i++) {
      const y = 1.72 + i * 0.98;
      await card(s, MX, y, 7.3, 0.88, { icon: rings[i][0], iconInline: true, title: rings[i][1], body: rings[i][2], fs: 11.5, tfs: 13, level: rings[i][3], levelTop: true });
    }
    // concentric visual
    const cx = 10.2, cy = 4.15;
    [[2.4, TINT], [1.9, SKY], [1.4, BLUE], [0.9, DEEP], [0.45, INK]].forEach((r, i) => {
      s.addShape(pres.shapes.OVAL, { x: cx - r[0], y: cy - r[0], w: r[0] * 2, h: r[0] * 2, fill: { color: r[1] }, line: { color: WHITE, width: 1.5 } });
    });
    s.addText("Client data", { x: cx - 0.45, y: cy - 0.2, w: 0.9, h: 0.4, fontSize: 9.5, bold: true, color: WHITE, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText("Security standards, encryption, identity and hosting are covered in section 04.", { x: MX, y: 6.65, w: 7.3, h: 0.25, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Chat: what it is for
  {
    const s = content("03  Functional  ·  Conversational assistant", "What the chat is for: quick answers from procedures, letters and history, without searching folders or asking colleagues", "Purpose of the chat and saved conversations", "P");
    const uses = [
      ["LuPenTool", "Preparers", ["“How did we answer a similar capital allowance query last year?”", "“What does our procedure say about attaching TP documentation?”"]],
      ["LuBadgeCheck", "Engagement leaders", ["“Summarise this letter, the draft and what changed since the last round”", "“Which of my clients have replies waiting for my sign-off?”"]],
      ["LuCrown", "Department heads", ["“Summarise open IRAS letters for Corporate Tax this month”", "“Which replies are overdue and who owns them?”"]],
      ["LuInbox", "Tax Operations", ["“Which letters could not be matched today, and why?”", "“Show agent runs that failed this week”"]],
    ];
    for (let i = 0; i < uses.length; i++) {
      const c = i % 2, r = Math.floor(i / 2);
      await card(s, MX + c * 4.02, 1.72 + r * 2.1, 3.87, 1.95, { icon: uses[i][0], iconInline: true, title: uses[i][1], body: uses[i][2], fs: 11, tfs: 13 });
    }
    s.addShape(pres.shapes.RECTANGLE, { x: 8.75, y: 1.72, w: 3.98, h: 4.05, fill: { color: INK }, line: { color: INK } });
    s.addText([
      { text: "How it behaves", options: { bold: true, fontSize: 14, color: WHITE, breakLine: true } },
      { text: "Answers cite their sources: procedures, letters, replies and history entries.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 8 } },
      { text: "It searches only what the user is allowed to see.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Conversations are saved, so a user can return to them or share them with a colleague who has the same access.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Counts and lists come from exact queries; AI writes the summary around them.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "It answers and finds. It does not change records or send anything.", options: { bullet: { indent: 12 }, paraSpaceBefore: 4 } },
    ], { x: 8.98, y: 1.9, w: 3.55, h: 3.75, fontSize: 11.5, color: "DCE6FF", margin: 0, valign: "top", isTextBox: true });
    s.addText("“Ask your data” is in the Lira Unity navigation. On the call, the live demo showed answers sourced from procedures, saved conversations and summaries for department heads. Prompts above are examples for PwC.", { x: MX, y: 6.0, w: CW, h: 0.5, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    note("Chat: citations, entitlement filtering and sharing of saved conversations to be confirmed for Lira Unity in discovery.");
  }

  // Conversational: chat with documents + chat to connect
  {
    const s = content("03  Functional  ·  Conversational assistant", "Users can ask questions across their documents, and ask the assistant to set up a new connection", "Chat to find information; chat to connect systems");
    // mock chat 1
    const chat = (x, title, turns, foot) => {
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 5.95, h: 4.0, fill: { color: TINT }, line: { color: TINT } });
      s.addText(title, { x: x + 0.25, y: 1.88, w: 5.4, h: 0.35, fontSize: 14, bold: true, color: INK, margin: 0, isTextBox: true });
      let y = 2.35;
      turns.forEach((t) => {
        const user = t[0] === "u";
        const w = user ? 4.0 : 5.0, xx = user ? x + 5.95 - 0.25 - w : x + 0.25;
        const h = t[2] || 0.62;
        s.addText(t[1], { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: xx, y, w, h, fill: { color: user ? BLUE : WHITE }, line: { color: user ? BLUE : HEX.line, width: 0.75 },
          color: user ? WHITE : INK, fontSize: 11, margin: 7, valign: "middle", isTextBox: true });
        y += h + 0.12;
      });
      s.addText(foot, { x, y: 5.85, w: 5.95, h: 0.75, fontSize: 11.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
    };
    chat(MX, "Ask your data", [
      ["u", "What did we tell IRAS about Harbourline’s prime movers last year?"],
      ["a", "In IRL-2026-0015 (signed off 7 Dec 2026) the reply stated six prime movers costing SGD 720,000, first used March–May 2026. Sources: Reply to IRAS (signed PDF), purchase invoices folder.", 1.0],
      ["u", "Show open CITQ letters due this month for my clients"],
      ["a", "3 letters, sorted by IRAS deadline. Open in tray →", 0.45],
    ], "Answers cite the documents they used, and only documents the user is entitled to see are searched. Where the sources do not support an answer, the assistant says so.");
    chat(MX + 6.18, "Chat to connect", [
      ["u", "Connect us to the SharePoint site Tax-Compliance-SG"],
      ["a", "SharePoint Online is in the connector catalogue. I’ve prepared the connection: site, library, folder mapping and departments that may use it. An admin must approve and sign in before it goes live.", 1.15],
      ["a", "Approved by Company Admin · connection tested · logged as a configuration change", 0.48],
    ], "The assistant drafts the connector from the catalogue (121 systems listed). Credentials and go-live always need an administrator, so a chat request can never open a data path on its own.");
    level(s, MX + 5.95 - lvW("P") - 0.2, 1.93, "P");
    level(s, MX + 6.18 + 5.95 - lvW("X") - 0.2, 1.93, "X", "Chat-initiated connector set-up with admin approval is our proposed design; confirm mechanism (e.g. MCP servers vs. native connector catalogue) in discovery.");
  }

  // Integration & storage configurability (functional view)
  {
    const s = content("03  Functional  ·  Connected systems", "Connectors are set up once and shared by departments; swapping Nextcloud for SharePoint is configuration", "Upstream/downstream systems; Nextcloud or SharePoint");
    shot(s, "v1_connectors.jpg", MX, 1.75, 7.4, [[0.03, 0.35], [0.03, 0.62], [0.75, 0.6], [0.5, 0.86]], 190 / 1000);
    s.addText("①  Central IRAS mailbox  ②  Taxpost DMS on Nextcloud  ③  Departments that use each connector  ④  Catalogue of 121 systems, including Salesforce, Dynamics 365, SAP S/4HANA, Oracle NetSuite, QuickBooks and Xero",
      { x: MX + 0.0, y: 3.27, w: 7.4, h: 0.5, fontSize: 11, color: GREY, margin: 0, isTextBox: true });
    // upstream -> Lira -> downstream
    const up = ["IRAS correspondence mailbox", "Client ERP / accounting data", "PwC practice and CRM systems"];
    const dn = ["DMS: Nextcloud or SharePoint", "myTax Portal (manual submission)", "Reporting and data warehouse"];
    up.forEach((t, i) => s.addText(t, { shape: pres.shapes.RECTANGLE, x: MX, y: 3.95 + i * 0.85, w: 2.3, h: 0.7, fill: { color: TINT }, line: { color: TINT }, fontSize: 11, color: INK, bold: true, align: "center", valign: "middle", margin: 3, isTextBox: true }));
    s.addText([{ text: "Lira Unity", options: { bold: true, fontSize: 15, color: WHITE, breakLine: true } }, { text: "Integrations · Pipelines · Event Hub · API", options: { fontSize: 10.5, color: "DCE6FF" } }],
      { shape: pres.shapes.RECTANGLE, x: MX + 2.75, y: 3.95, w: 1.95, h: 2.4, fill: { color: BLUE }, line: { color: BLUE }, align: "center", valign: "middle", margin: 5, isTextBox: true });
    dn.forEach((t, i) => s.addText(t, { shape: pres.shapes.RECTANGLE, x: MX + 5.1, y: 3.95 + i * 0.85, w: 2.3, h: 0.7, fill: { color: TINT }, line: { color: TINT }, fontSize: 11, color: INK, bold: true, align: "center", valign: "middle", margin: 3, isTextBox: true }));
    for (let i = 0; i < 3; i++) { arrow(s, MX + 2.32, 4.3 + i * 0.85, MX + 2.73, 4.3 + i * 0.85); arrow(s, MX + 4.72, 4.3 + i * 0.85, MX + 5.08, 4.3 + i * 0.85); }
    // swap explanation
    await card(s, 8.3, 1.75, 4.43, 4.5, { icon: "LuFolderSync", title: "Swapping the document store", fs: 12,
      body: ["Workflows and agents call a logical “DMS” connection, not a product", "To move to SharePoint: add the SharePoint connector, map site, library and folder pattern, test, then switch the departments over", "No change to workflows, rules or agent playbooks", "Existing files can be re-homed with the Migration Hub, keeping their links on each record"],
      level: ["P", "Logical DMS abstraction and SharePoint connector availability to be confirmed; catalogue shown in demo lists 121 systems. Varun stated on the call the same connector approach works with SharePoint."] });
    s.addText("Data flows, APIs, databases and integration patterns are detailed in section 04.", { x: MX, y: 6.5, w: 7.4, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Pluggable third-party services
  {
    const s = content("03  Functional  ·  Third-party services", "Every outside service is a pluggable provider: PwC chooses it per department, and can change it without touching workflows", "Configurable third-party services", "P");
    shot(s, "v1_providers.jpg", MX, 1.75, 6.2, [[0.03, 0.09], [0.03, 0.385], [0.03, 0.7], [0.5, 0.7], [0.3, 0.955]], 480 / 1400);
    s.addText("From the demo (Connect → Integrations): ①  voice  ②  WhatsApp  ③  AI providers: a local model and Lira 2.1 on AWS Bedrock (ap-southeast-2) both active  ④  each provider is assigned per department  ⑤  available AI providers include Lira Local, Anthropic, OpenAI, Mistral, AWS Bedrock, Gemini and OpenAI-compatible endpoints",
      { x: MX, y: 4.0, w: 6.2, h: 1.1, fontSize: 11, color: GREY, margin: 0, valign: "top", isTextBox: true });
    const D = { text: "Demonstrated", options: { color: GREEN, bold: true } };
    const P = { text: "Platform capability", options: { color: BLUE, bold: true } };
    const X = { text: "Proposed approach", options: { color: "B98900", bold: true } };
    const rows = [
      ["Service", "Options for PwC", "Level"],
      ["AI model", "Private Lira LLM; or PwC’s approved provider, per department", D],
      ["Document store", "Nextcloud (demo) or SharePoint", P],
      ["Mailbox", "Microsoft 365 / Exchange shared mailbox", P],
      ["Single sign-on", "Microsoft Entra ID, Okta or other SAML/OIDC", P],
      ["Notifications", "Email (demo), Microsoft Teams, WhatsApp", P],
      ["E-signature", "DocuSign, Adobe Sign, Sign with Singpass", X],
      ["OCR for scanned post", "Platform OCR or PwC’s existing service", X],
    ];
    table(s, rows, 7.05, 1.72, 5.68, [1.55, 2.73, 1.4], { fs: 10.5, rowH: 0.52 });
    s.addText([{ text: "Why it matters  ", options: { bold: true, color: INK } }, { text: "Workflows and agents call a logical service (“the DMS”, “the AI model”), so swapping a provider is an administrator change with its own version and audit entry, with no change to workflows, rules or agent playbooks.", options: { color: GREY } }],
      { x: MX, y: 5.2, w: 6.2, h: 1.2, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    note("Third-party services: confirm SharePoint, Microsoft 365 mailbox, Entra ID/Okta SSO and Teams connectors; e-signature and OCR options are proposed.");
  }

  // Dashboards
  {
    const s = content("03  Functional  ·  Management visibility", "Dashboards show department heads and leaders what is due, stuck or overdue, without asking for status by email", "Management dashboards", "P");
    // illustrative KPI tiles
    const k = [["Open letters", "[ ]"], ["Due in 7 days", "[ ]"], ["Overdue", "[ ]"], ["Waiting on client", "[ ]"]];
    k.forEach((t, i) => {
      const x = MX + i * 1.95;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 1.82, h: 1.05, fill: { color: i === 2 ? RED : TINT }, line: { color: i === 2 ? RED : TINT } });
      s.addText(t[1], { x: x + 0.15, y: 1.8, w: 1.5, h: 0.55, fontFace: "Arial", fontSize: 24, bold: true, color: i === 2 ? WHITE : BLUE, margin: 0, valign: "middle", isTextBox: true });
      s.addText(t[0], { x: x + 0.15, y: 2.35, w: 1.6, h: 0.35, fontSize: 11, color: i === 2 ? WHITE : GREY, margin: 0, valign: "middle", isTextBox: true });
    });
    // illustrative bar chart: letters by stage
    const st = [["Match", 2], ["Draft", 9], ["EL review", 5], ["Dept head", 1], ["Client", 6], ["Submit", 3]];
    s.addText("Open letters by stage (illustrative layout)", { x: MX, y: 3.0, w: 7.6, h: 0.3, fontSize: 12, bold: true, color: INK, margin: 0, isTextBox: true });
    s.addChart(pres.charts.BAR, [{ name: "Letters", labels: st.map((x) => x[0]), values: st.map((x) => x[1]) }], {
      x: MX, y: 3.3, w: 7.6, h: 3.1, barDir: "col", chartColors: [HEX.blue], showValue: false, valAxisHidden: true, valGridLine: { style: "none" },
      catAxisLabelColor: HEX.grey, catAxisLabelFontSize: 10, catAxisLineShow: false, showLegend: false, barGapWidthPct: 60,
    });
    const v = [
      ["Department head", "Due and overdue by team; SLA breaches; work in progress per person; letters waiting for their approval"],
      ["Engagement leader", "My clients’ letters by stage; replies waiting for my sign-off; client approvals outstanding"],
      ["Tax Operations", "Unmatched letters; failed agent runs; the daily deadline list"],
      ["Quality and Risk", "Send-backs and client change requests; turnaround by stage; AI drafts sampled"],
      ["Leadership", "Volumes by letter type and department; on-time reply rate; trend by month"],
    ];
    v.forEach((r, i) => s.addText([{ text: r[0], options: { bold: true, color: INK, breakLine: true } }, { text: r[1], options: { color: GREY } }],
      { x: 8.55, y: 1.75 + i * 0.93, w: 4.18, h: 0.85, fontSize: 11, margin: 0, valign: "top", isTextBox: true }));
    s.addText("Numbers are placeholders. Views are built on exact queries over the letter records, and are scoped by department like everything else.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    note("Dashboards: “Reports” is in the Lira Unity navigation; confirm dashboard builder capabilities and per-role views in discovery.");
  }

  // Data migration
  {
    const s = content("03  Functional  ·  Data migration", "Seven years of compliance filings move in phases: active work goes live, history becomes searchable and read-only", "Data migration scope and approach", "P");
    const scope = [
      ["In scope", GREEN, ["Compliance data only", "7 years of filing history", "Structured data: dates, people, clients, references", "~4,000 active records", "Inactive and historical records"]],
      ["Out of scope (this phase)", RED, ["Advisory engagement data", "Records outside the 7-year window", "Data cleansing beyond the agreed rules"]],
    ];
    scope.forEach((sc, i) => {
      const y = 1.75 + i * 2.35;
      s.addText(sc[0], { x: MX, y, w: 3.8, h: 0.35, fontSize: 14, bold: true, color: sc[1], margin: 0, isTextBox: true });
      s.addText(sc[2].map((t, j) => ({ text: t, options: { bullet: { indent: 14 }, breakLine: j < sc[2].length - 1, paraSpaceAfter: 3 } })), { x: MX, y: y + 0.4, w: 3.8, h: 1.8, fontSize: 12.5, color: INK, margin: 0, valign: "top", isTextBox: true });
    });
    const ph = [
      ["1", "Discover and profile", "Inventory sources, volumes and quality; agree the record types to bring across"],
      ["2", "Map", "Map fields to the Lira data model, clients by UEN and people to staff roles"],
      ["3", "Cleanse and enrich", "De-duplicate clients, standardise dates and references, link documents"],
      ["4", "Migrate in waves", "Historical first as read-only, then active records with their current stage"],
      ["5", "Reconcile", "Counts, checksums and sample checks signed off by PwC"],
      ["6", "Cut over", "Freeze, delta load, go-live, hypercare"],
    ];
    ph.forEach((p, i) => {
      const x = 4.75 + (i % 3) * 2.68, y = 1.75 + Math.floor(i / 3) * 2.0;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.52, h: 1.82, fill: { color: i < 3 ? TINT : WHITE }, line: { color: HEX.line, width: 0.75 } });
      s.addText(p[0], { x: x + 0.18, y: y + 0.12, w: 0.6, h: 0.5, fontFace: "Arial", fontSize: 24, bold: true, color: BLUE, margin: 0, isTextBox: true });
      s.addText([{ text: p[1], options: { bold: true, fontSize: 13, color: INK, breakLine: true } }, { text: p[2], options: { fontSize: 11, color: GREY } }],
        { x: x + 0.18, y: y + 0.62, w: 2.2, h: 1.15, margin: 0, valign: "top", isTextBox: true });
    });
    s.addText([{ text: "Migration Hub  ", options: { bold: true, color: INK } }, { text: "is a Lira Unity module (Connect → Migration Hub). Migrated records carry a “migrated” source label in their history, so audit evidence is not mixed with live activity.", options: { color: GREY } }],
      { x: 4.75, y: 5.85, w: 7.98, h: 0.6, fontSize: 11.5, margin: 0, isTextBox: true });
    note("Migration figures (7 years, ~4,000 active, compliance only) from PwC brief; Migration Hub capabilities, source systems and historical volumes confirmed in discovery.");
    s.addText("Volumes and source systems are confirmed in discovery (phase 1 above).", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Functional recap
  {
    const s = content("03  Functional  ·  Summary", "How the functional solution answers PwC’s requirements");
    const D = (t) => ({ text: t, options: { color: GREEN, bold: true } });
    const P = (t) => ({ text: t, options: { color: BLUE, bold: true } });
    const X = (t) => ({ text: t, options: { color: "B98900", bold: true } });
    const rows = [
      ["PwC requirement", "How it is met", "Level"],
      ["Co-pilot: agents work, humans decide", "Agents read, draft, file and remind; preparer, EL and client gates are mandatory", D("Demonstrated")],
      ["Who plays which role", "Eight personas mapped to stages, access roles and staff roles", D("Demonstrated")],
      ["User hierarchy, RBAC and permissions", "Departments, access roles and staff roles; proposed PwC matrix", P("Demonstrated + platform")],
      ["Workflow, approval and escalation", "Workflow designer, SLAs, rules; optional department-head stage", P("Demonstrated + platform")],
      ["Mailbox intake: frequency and keywords", "Event-driven on PwC’s mailbox; configurable pick-up rules", P("Demonstrated + platform")],
      ["Changes without re-investment", "Versioned workflows, rules, roles and letter types; YA tables", X("Platform + proposed")],
      ["Audit and version history preserved", "Append-only history; in-flight letters keep their version", D("Demonstrated")],
      ["AI output checked; guardrails", "Grounding, placeholders, human gates, completeness check, five guardrail layers", P("Demonstrated + platform")],
      ["Client access and sign-off", "Private approval page, change requests, new link per version; OTP and e-signature", X("Demonstrated + proposed")],
      ["Leave, reassignment, back and forward", "Redirect, send back, re-route on team change; leave delegation", X("Demonstrated + proposed")],
      ["Chat over documents; chat to connect", "Ask your data with sources and saved conversations; governed connector requests", X("Platform + proposed")],
      ["Chinese walls and confidentiality", "Department, engagement and restricted-client walls; access-aware AI", X("Demonstrated + proposed")],
      ["Connectors and third-party services", "121-system catalogue; Nextcloud or SharePoint; AI provider per department", P("Demonstrated + platform")],
      ["Dashboards and other letter types", "Role-based views; new letter types from templates", P("Platform capability")],
      ["7-year compliance data migration", "Six-phase migration through Migration Hub", P("Platform capability")],
    ];
    table(s, rows, MX, 1.68, CW, [3.7, 6.2, 2.23], { fs: 10, rowH: 0.31 });
  }

  // ======================= 04 TECHNICAL =======================
  section("04 Technical solution");
  divider("04", "Technical solution", "Three hosting options and three environments, then the reference design behind them: sizing, private AI model, security, continuity and operations.");
  const SRC = (t) => ({ text: t, options: { color: t === "Built in" ? GREEN : BLUE, bold: true } });
  const zone = (x, y, w, h, label, note0) => {
    s0.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: TINT }, line: { color: HEX.line, width: 0.75 } });
    s0.addText([{ text: label, options: { bold: true, color: INK } }, { text: note0 ? "   " + note0 : "", options: { color: HEX.mute } }], { x: x + 0.12, y: y + 0.04, w: w - 0.24, h: 0.24, fontSize: 9.5, margin: 0, isTextBox: true });
  };
  const comp = (x, y, w, h, t, sub, hl) => s0.addText([{ text: t, options: { bold: true, color: hl ? WHITE : INK, breakLine: true } }, { text: sub, options: { color: hl ? "DCE6FF" : GREY } }],
    { shape: pres.shapes.RECTANGLE, x, y, w, h, fill: { color: hl ? BLUE : WHITE }, line: { color: hl ? BLUE : HEX.line, width: 0.75 }, fontSize: 9.5, margin: 5, valign: "middle", isTextBox: true });
  let s0;

  // ---------------- HOSTING OPTIONS (answers PwC email questions 1-3) ----------------
  const OPT = [
    { k: "1", t: "Option 1  ·  Appinventiv hosts, platform as a service", short: "Appinventiv hosts (PaaS)" },
    { k: "2", t: "Option 2  ·  Appinventiv hosts, data stays in PwC’s Azure", short: "Appinventiv hosts, data in PwC" },
    { k: "3", t: "Option 3  ·  PwC hosts in its own Azure tenant", short: "PwC hosts" },
  ];
  {
    const s = content("04  Technical  ·  Hosting options", "Three ways to run Lira Unity: PwC chooses where processing happens and where its data lives", "PwC email, questions 1 to 3");
    const Y = { text: "", options: {} };
    const rows = [
      ["", OPT[0].short, OPT[1].short, OPT[2].short],
      ["Where Lira Unity runs (application, agents, workflow)", "Appinventiv’s dedicated environment for PwC, on Azure in Singapore", "Appinventiv’s dedicated environment for PwC, on Azure in Singapore", "PwC’s Azure subscription (Southeast Asia region)"],
      ["Where AI processing happens (the model)", "Private model in the same Appinventiv environment", "Private model in the same Appinventiv environment", "Private model on GPUs in PwC’s subscription"],
      ["Where PwC data is stored", "Appinventiv environment, Singapore", "PwC’s Azure tenant, Singapore. Appinventiv keeps no copies", "PwC’s Azure tenant, Singapore"],
      ["What Appinventiv holds", "Everything, encrypted, single-tenant", "Configuration only (workflows, agents, settings) and service metrics", "Nothing. Access only when PwC grants it"],
      ["Link to PwC systems", "Private connection (VPN or Azure Private Link)", "Azure Private Link to PwC’s data stores and systems", "Inside PwC’s network"],
      ["Who runs it day to day", "Appinventiv", "Appinventiv, with PwC owning the data stores", "PwC IT, with Appinventiv support"],
      ["Updates", "Applied by Appinventiv, notified in advance", "Applied by Appinventiv, notified in advance", "Delivered by Appinventiv; PwC chooses the window"],
      ["Infrastructure cost", "In the subscription", "Platform in the subscription; data stores billed to PwC’s Azure", "PwC’s Azure bill"],
      ["Time to first environment", "Fastest", "Medium: private link and PwC data stores to set up", "Longest: depends on PwC provisioning, incl. GPU quota"],
    ];
    table(s, rows, MX, 1.62, CW, [2.95, 3.06, 3.06, 3.06], { fs: 10.5, rowH: 0.43 });
    s.addText("In every option: data stays in Singapore, the AI model is private (no public AI service), the model is not trained on PwC data, and there are three environments: development, staging and production.", { x: MX, y: 6.05, w: CW, h: 0.55, fontSize: 11.5, bold: true, color: DEEP, margin: 0, valign: "top", isTextBox: true });
    level(s, W - MX - lvW("X"), 6.62, "X", "Hosting options 1–3: confirm Appinventiv can run a dedicated single-tenant environment on Azure Southeast Asia (options 1 and 2), and that Lira's data stores can sit in the client's tenant while the application runs in ours (option 2), including latency and support model.");
  }

  // architecture diagram per option
  const box = (s, x, y, w, h, title, fill, line, tcolor) => {
    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: line, width: 1.25, dashType: "solid" }, objectName: title });
    s.addText(title, { x: x + 0.12, y: y + 0.06, w: w - 0.24, h: 0.3, fontSize: 11, bold: true, color: tcolor || INK, margin: 0, isTextBox: true });
  };
  const node = (s, x, y, w, h, t, sub, hl) => s.addText([{ text: t, options: { bold: true, color: hl ? WHITE : INK, breakLine: !!sub } }, { text: sub || "", options: { color: hl ? "DCE6FF" : GREY } }],
    { shape: pres.shapes.RECTANGLE, x, y, w, h, fill: { color: hl ? BLUE : WHITE }, line: { color: hl ? BLUE : HEX.line, width: 0.75 }, fontSize: 9.5, margin: 4, valign: "middle", align: "center", isTextBox: true });
  const tag = (s, x, y, t, color) => pill(s, t, x, y, 0.32 + t.length * 0.068, color, color === AMBER ? INK : WHITE, 8.5, 0.24);
  const legend = (s) => {
    tag(s, MX, 6.62, "PROCESSING", BLUE); s.addText("where letters are read, drafted and worked on", { x: MX + 1.1, y: 6.6, w: 3.6, h: 0.28, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    tag(s, MX + 4.5, 6.62, "DATA AT REST", GREEN); s.addText("where PwC data is stored", { x: MX + 5.78, y: 6.6, w: 2.4, h: 0.28, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
  };
  const pwcSide = (s, x, y, w, h, extra) => {
    box(s, x, y, w, h, "PwC Singapore  ·  Azure tenant and Microsoft 365", "F3F7F1", GREEN);
    node(s, x + 0.2, y + 0.45, 1.55, 0.6, "Entra ID", "SSO, MFA, joiners and leavers");
    node(s, x + 1.9, y + 0.45, 1.55, 0.6, "IRAS mailbox", "Exchange Online");
    node(s, x + 0.2, y + 1.15, 1.55, 0.6, "SharePoint", "client folders");
    node(s, x + 1.9, y + 1.15, 1.55, 0.6, "Staff database", "SQL Server");
    if (extra) extra();
  };
  const users = (s, x, y) => node(s, x, y, 1.7, 0.75, "PwC users", "browser or mobile, through SSO");

  // Option 1
  {
    const s = content("04  Technical  ·  " + OPT[0].short, "Option 1: Appinventiv hosts everything in a dedicated environment for PwC; processing and data are both in Singapore", "PwC email, question 1");
    users(s, MX, 2.2);
    box(s, 3.0, 1.65, 5.6, 4.7, "Appinventiv  ·  dedicated PwC environment  ·  Azure Southeast Asia (Singapore)", TINT, BLUE, DEEP);
    node(s, 3.2, 2.15, 2.5, 0.75, "Edge", "web application firewall, TLS, private endpoints");
    node(s, 5.9, 2.15, 2.5, 0.75, "Lira Unity", "workflow, agents, Agent Studio, governance", true);
    node(s, 3.2, 3.15, 2.5, 0.75, "Private AI model", "Lira LLM or open-source, on dedicated GPUs", true);
    node(s, 5.9, 3.15, 2.5, 0.75, "Connectors", "mailbox, SharePoint, SQL, Teams");
    node(s, 3.2, 4.15, 2.5, 0.75, "Case database", "PostgreSQL, vector index, audit log");
    node(s, 5.9, 4.15, 2.5, 0.75, "Document store", "letters and signed replies, encrypted");
    s.addText("Dev  ·  Staging  ·  Production: separate, same design, smaller sizes outside production", { x: 3.2, y: 5.1, w: 5.2, h: 0.35, fontSize: 9.5, italic: true, color: GREY, margin: 0, isTextBox: true });
    tag(s, 3.2, 5.6, "PROCESSING", BLUE); tag(s, 4.35, 5.6, "DATA AT REST", GREEN);
    s.addText("both here", { x: 5.65, y: 5.58, w: 1.5, h: 0.28, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    pwcSide(s, 9.0, 1.65, 3.73, 2.05);
    arrow(s, MX + 1.7, 2.58, 3.2, 2.52, BLUE);
    arrow(s, 9.0, 3.1, 8.4, 3.5, HEX.mute, 1.25, "dash");
    s.addText("private connection; Lira reads the mailbox, files to SharePoint, syncs staff", { x: 9.0, y: 3.78, w: 3.73, h: 0.55, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    s.addText([{ text: "Data residency  ", options: { bold: true, color: INK } }, { text: "All PwC data, prompts, vectors and logs stay in Azure Southeast Asia (Singapore). The environment is single-tenant: no other client shares its database, model or GPUs.", options: { color: GREY } }],
      { x: 9.0, y: 4.45, w: 3.73, h: 1.9, fontSize: 10.5, margin: 0, valign: "top", isTextBox: true });
    legend(s);
  }

  // Option 2
  {
    const s = content("04  Technical  ·  " + OPT[1].short, "Option 2: Appinventiv runs the platform; PwC’s data stays in PwC’s Azure tenant and is processed in memory", "PwC email, question 2");
    users(s, MX, 2.2);
    box(s, 3.0, 1.65, 4.6, 3.1, "Appinventiv  ·  dedicated PwC environment  ·  Azure Singapore", TINT, BLUE, DEEP);
    node(s, 3.2, 2.15, 2.0, 0.75, "Edge", "WAF, TLS");
    node(s, 5.4, 2.15, 2.0, 0.75, "Lira Unity", "workflow, agents, governance", true);
    node(s, 3.2, 3.15, 2.0, 0.75, "Private AI model", "on dedicated GPUs", true);
    node(s, 5.4, 3.15, 2.0, 0.75, "Configuration", "workflows, agents, settings; no PwC content");
    tag(s, 3.2, 4.15, "PROCESSING", BLUE);
    s.addText("in memory; nothing kept", { x: 4.35, y: 4.13, w: 2.6, h: 0.28, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    box(s, 8.0, 1.65, 4.73, 4.7, "PwC  ·  Azure tenant (Singapore)", "F3F7F1", GREEN, "0B6B50");
    node(s, 8.2, 2.15, 2.1, 0.75, "Private Link endpoint", "no internet path; only Lira’s service can connect", true);
    node(s, 10.45, 2.15, 2.1, 0.75, "Case database", "Azure PostgreSQL, PwC keys");
    node(s, 8.2, 3.15, 2.1, 0.75, "Audit and AI logs", "to PwC’s SIEM");
    node(s, 10.45, 3.15, 2.1, 0.75, "Document store", "Azure Blob, PwC keys");
    node(s, 8.2, 4.15, 1.4, 0.65, "Entra ID", "SSO");
    node(s, 9.75, 4.15, 1.4, 0.65, "Mailbox, SharePoint", "");
    node(s, 11.3, 4.15, 1.25, 0.65, "Staff SQL", "");
    tag(s, 8.2, 5.05, "DATA AT REST", GREEN);
    s.addText("all PwC data stays here", { x: 9.5, y: 5.03, w: 3.0, h: 0.28, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    arrow(s, MX + 1.7, 2.58, 3.2, 2.52, BLUE);
    arrow(s, 7.4, 2.52, 8.2, 2.52, GREEN, 2);
    s.addText([
      { text: "How it works  ", options: { bold: true, color: INK } },
      { text: "Lira reads a letter or record from PwC’s stores over the private link, works on it in memory, and writes the result back. Caches are cleared after each step. The model keeps no prompts. Keys stay in PwC’s Key Vault, so PwC can cut access at any time.", options: { color: GREY } },
    ], { x: 3.0, y: 4.95, w: 4.6, h: 1.55, fontSize: 10.5, margin: 0, valign: "top", isTextBox: true });
    s.addText([{ text: "Trade-off  ", options: { bold: true, color: INK } }, { text: "Each step reads across the private link, so it is a little slower than option 1 and PwC pays for the data stores in its own Azure.", options: { color: GREY } }],
      { x: 8.2, y: 5.45, w: 4.4, h: 0.85, fontSize: 10.5, margin: 0, valign: "top", isTextBox: true });
    legend(s);
    note("Option 2 design (Lira's case DB, documents, vectors and logs in the client's tenant, accessed over Private Link; no persistent content in our environment) is our proposal from the call. On the call it was said that knowledge graphs and metadata stay in our system: confirm with the tech team which stores can live in PwC's tenant.");
  }

  // Option 3
  {
    const s = content("04  Technical  ·  " + OPT[2].short, "Option 3: PwC hosts Lira Unity in its own Azure tenant; processing and data never leave PwC", "PwC email, question 3");
    users(s, MX, 2.2);
    box(s, 3.0, 1.65, 9.73, 4.7, "PwC  ·  Azure subscription, Southeast Asia (Singapore), three availability zones", "F3F7F1", GREEN, "0B6B50");
    node(s, 3.2, 2.15, 2.2, 0.75, "Edge", "Application Gateway with WAF");
    node(s, 5.6, 2.15, 2.3, 0.75, "Lira Unity on AKS", "web, API, workers, workflow engine", true);
    node(s, 8.1, 2.15, 2.2, 0.75, "Private AI model", "H100 GPU virtual machines", true);
    node(s, 10.5, 2.15, 2.0, 0.75, "AI services", "embeddings, reranker");
    node(s, 3.2, 3.15, 2.2, 0.75, "Azure PostgreSQL", "zone-redundant, pgvector");
    node(s, 5.6, 3.15, 2.3, 0.75, "Blob storage", "documents, zone-redundant");
    node(s, 8.1, 3.15, 2.2, 0.75, "Redis", "queues and cache");
    node(s, 10.5, 3.15, 2.0, 0.75, "Key Vault", "PwC-managed keys");
    node(s, 3.2, 4.15, 2.2, 0.75, "Entra ID", "SSO, PIM for admins");
    node(s, 5.6, 4.15, 2.3, 0.75, "Mailbox, SharePoint, SQL", "PwC’s existing systems");
    node(s, 8.1, 4.15, 2.2, 0.75, "Container registry", "signed Lira images");
    node(s, 10.5, 4.15, 2.0, 0.75, "Monitor and Sentinel", "logs to PwC’s SIEM");
    tag(s, 3.2, 5.15, "PROCESSING", BLUE); tag(s, 4.35, 5.15, "DATA AT REST", GREEN);
    s.addText("both inside PwC. Development, staging and production are separate subscriptions or VNets", { x: 5.65, y: 5.13, w: 6.9, h: 0.3, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
    s.addText([{ text: "Appinventiv access  ", options: { bold: true, color: INK } }, { text: "None by default. For upgrades or a P1 incident, PwC grants time-limited access through Entra PIM; every session is logged.", options: { color: GREY } }],
      { x: 3.2, y: 5.55, w: 9.3, h: 0.6, fontSize: 10.5, margin: 0, valign: "top", isTextBox: true });
    arrow(s, MX + 1.7, 2.58, 3.2, 2.52, BLUE);
    s.addText("Sizing per environment is on the next slide.", { x: MX, y: 3.3, w: 2.2, h: 0.6, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    legend(s);
  }

  // Recommended Azure infrastructure, per environment
  {
    const s = content("04  Technical  ·  Recommended infrastructure", "Recommended Azure infrastructure when PwC hosts (option 3): three environments, production zone-redundant", "PwC email, question 3 and three environments");
    const rows = [
      ["Component", "Production (600 users, 250 at peak)", "Staging (pre-production)", "Development"],
      ["Region and resilience", "Southeast Asia (Singapore), spread over 3 availability zones", "Southeast Asia, one zone", "Southeast Asia, one zone"],
      ["Edge", "Application Gateway WAF v2, zone-redundant", "Application Gateway WAF v2", "Shared with staging"],
      ["Application and workers (AKS)", "3 nodes, 16 vCPU / 64 GB each (D16s v5), one per zone", "2 nodes, 8 vCPU / 32 GB (D8s v5)", "2 nodes, 4 vCPU / 16 GB (D4s v5)"],
      ["AI model (GPU)", "4 × NC80adis H100 v5: 8 × H100 NVL 94 GB, 4 model replicas over 2 zones", "1 × NC80adis H100 v5: 2 × H100, 1 replica", "1 × NC40ads H100 v5: 1 × H100, or share staging’s on a schedule"],
      ["AI services", "1 GPU VM for embeddings and reranker", "Shared with development", "Shared with staging"],
      ["Database", "Azure PostgreSQL Flexible, 16 vCPU / 128 GB, zone-redundant HA, 2 TB", "8 vCPU / 64 GB, 512 GB", "4 vCPU / 16 GB, 256 GB"],
      ["Cache and queue", "Azure Cache for Redis Premium, zone-redundant", "Redis Standard", "Redis Standard (small)"],
      ["Documents", "Blob storage, zone-redundant, about 6 TB in year 1", "Blob, 1 TB", "Blob, 0.5 TB"],
      ["Security and operations", "Key Vault with PwC keys, private endpoints, Defender for Cloud, Azure Monitor to Sentinel, Azure Backup (35 days)", "Same controls", "Same controls; no production data"],
    ];
    table(s, rows, MX, 1.62, CW, [2.45, 4.18, 2.75, 2.75], { fs: 10, rowH: 0.42 });
    s.addText("Totals: 11 H100 GPUs across the three environments (8 + 2 + 1). The sizes follow the reference design in this section and are confirmed by a load test before go-live. GPU quota in Southeast Asia must be requested from Microsoft early: it has the longest lead time.", { x: MX, y: 5.95, w: CW, h: 0.6, fontSize: 10.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
    level(s, W - MX - lvW("X"), 6.62, "X", "Azure SKU mapping is our proposal: confirm NC80adis/NC40ads H100 v5 availability and quota in Southeast Asia (az vm list-skus) and the AI-services GPU size with the tech team.");
  }

  // Three environments & promotion
  {
    const s = content("04  Technical  ·  Environments", "Development, staging and production are separate; a process moves forward only as an approved, versioned package", "Three environments and release control");
    const env = [
      ["Development", "Build and change workflows, agents and templates. Synthetic or masked data only.", "Builders, developers"],
      ["Staging", "Sandbox scenarios and user testing on a production-like copy; load tests and model upgrades.", "Testers, process owners"],
      ["Production", "Live letters for 600 users. Changes arrive only as approved packages.", "All users"],
    ];
    env.forEach((e, i) => {
      const x = MX + i * 4.25;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 3.7, h: 1.85, fill: { color: i === 2 ? BLUE : TINT }, line: { color: i === 2 ? BLUE : HEX.line } });
      s.addText([{ text: e[0], options: { bold: true, fontSize: 15, color: i === 2 ? WHITE : INK, breakLine: true } }, { text: e[1], options: { fontSize: 11, color: i === 2 ? "DCE6FF" : GREY, breakLine: true } }, { text: "Users: " + e[2], options: { fontSize: 10.5, bold: true, color: i === 2 ? WHITE : DEEP } }],
        { x: x + 0.2, y: 1.85, w: 3.3, h: 1.65, margin: 0, valign: "top", isTextBox: true });
      if (i < 2) { arrow(s, x + 3.72, 2.67, x + 4.23, 2.67, BLUE, 2); }
    });
    s.addText("approve", { x: MX + 3.68, y: 2.3, w: 0.6, h: 0.25, fontSize: 8.5, color: DEEP, bold: true, margin: 0, align: "center", isTextBox: true });
    s.addText("approve", { x: MX + 7.93, y: 2.3, w: 0.6, h: 0.25, fontSize: 8.5, color: DEEP, bold: true, margin: 0, align: "center", isTextBox: true });
    const rows = [
      ["Question from the call", "How it works"],
      ["How do I move what we taught the system from development to production?", "What Lira “learns” is configuration: workflows, agent playbooks, prompts, letter templates, rules and knowledge sources. A tested version is exported as one signed package and imported into the next environment. No code is deployed."],
      ["How do we stop someone deploying the wrong thing by accident?", "Promotion needs a named approver (maker-checker), as in the demo’s Governance approval. Production accepts only packages that passed staging. Every promotion is in the audit trail."],
      ["What if something wrong reaches production?", "Roll back to the previous version in one step. Letters already under way keep the version they started on."],
      ["Do developers and testers need production licences?", "No. Non-production environments are priced as their own lines, not by the number of people who use them."],
    ];
    table(s, rows, MX, 3.85, CW, [4.1, 8.03], { fs: 10.5, rowH: 0.5 });
    level(s, W - MX - lvW("X"), 6.62, "X", "Separate dev/staging/prod with package export/import between environments: the product today runs sandbox + live in one environment (versions, approval). Confirm the export/import mechanism and its effort with the tech team.");
  }

  // HA and BCP
  {
    const s = content("04  Technical  ·  Availability and continuity", "High availability inside Singapore across three zones, with a disaster-recovery choice for PwC to make", "HA and BCP");
    const cards = [
      ["LuServer", "High availability (all options)", ["Every tier has at least two members, spread over Azure availability zones in Singapore", "Losing a server or a whole zone does not stop the service", "Target: 99.9% a month in production"]],
      ["LuDatabaseBackup", "Backups", ["Database: continuous log backup, point-in-time restore for 35 days", "Documents: versioned, soft-delete, immutable copies", "Restore tested monthly in staging"]],
      ["LuLifeBuoy", "Disaster recovery: PwC chooses", ["A: second copy in Azure East Asia (Hong Kong), only if PwC allows data outside Singapore", "B: standby in PwC’s own Singapore data centre", "C: rebuild in Singapore from backups (longer recovery)"]],
      ["LuTarget", "Recovery targets", ["Zone failure: no data lost, service continues", "Regional disaster: RPO 15 minutes, RTO 4 hours (options A or B)", "Runbook rehearsed every quarter"]],
    ];
    for (let i = 0; i < 4; i++) {
      const c = i % 2, r = Math.floor(i / 2);
      await card(s, MX + c * 6.18, 1.72 + r * 2.15, 5.95, 2.0, { icon: cards[i][0], iconInline: true, title: cards[i][1], body: cards[i][2], fs: 11.5 });
    }
    s.addText([{ text: "Licences for standby  ", options: { bold: true, color: INK } }, { text: "High availability and DR do not need a second licence per user. Standby capacity is a separate, visible line in the commercials.", options: { color: GREY } }],
      { x: MX, y: 6.12, w: CW - 2.2, h: 0.5, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
    level(s, W - MX - lvW("P"), 6.62, "P", "HA/DR: Azure Southeast Asia has availability zones; its paired region is East Asia (Hong Kong). Confirm standby pricing treatment (no per-user licence; standby line) with the commercial team.");
  }

  // Updates & maintenance when PwC hosts
  {
    const s = content("04  Technical  ·  Updates when PwC hosts", "When PwC hosts, PwC still gets every new release and connector, and decides when to install it", "Maintenance of a self-hosted platform");
    const steps = [
      ["Release", "Appinventiv publishes a signed release: new features, connectors, fixes and release notes"],
      ["Deliver", "Images are copied to PwC’s container registry, after PwC’s own security scan"],
      ["Stage", "PwC (or Appinventiv, with time-limited access) installs it in staging and runs the regression scenarios"],
      ["Approve", "PwC’s change board approves; installed in production in PwC’s window, with rollback ready"],
    ];
    steps.forEach((st, i) => {
      const x = MX + i * 3.08;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 2.9, h: 1.9, fill: { color: i === 3 ? BLUE : TINT }, line: { color: i === 3 ? BLUE : TINT } });
      s.addText([{ text: (i + 1) + "  " + st[0], options: { bold: true, fontSize: 15, color: i === 3 ? WHITE : INK, breakLine: true } }, { text: st[1], options: { fontSize: 11, color: i === 3 ? "DCE6FF" : GREY } }],
        { x: x + 0.18, y: 1.85, w: 2.55, h: 1.7, margin: 0, valign: "top", isTextBox: true });
    });
    const rows = [
      ["Item", "Commitment"],
      ["Feature releases", "Every quarter, with release notes and an upgrade guide"],
      ["Security patches", "Monthly; critical fixes within 72 hours"],
      ["Supported versions", "Current and previous release (N and N-1), so PwC is never forced to upgrade at short notice"],
      ["New connectors", "Included in the subscription; a connector built for PwC alone is a change request"],
      ["Who installs", "PwC IT, or Appinventiv under PwC’s change control; included in yearly maintenance"],
      ["Example from the call", "PwC installs on 1 January 2027. Features released on 4 April arrive in the next upgrade PwC schedules"],
    ];
    table(s, rows, MX, 3.9, CW, [2.8, 9.33], { fs: 10.5, rowH: 0.37 });
    level(s, W - MX - lvW("X"), 6.62, "X", "Self-hosted update model (quarterly releases, N/N-1 support, 72 h critical fixes, delivery via client registry): confirm cadence and support window with the product team.");
  }

  // Security clearance pack
  {
    const s = content("04  Technical  ·  Security clearance", "For PwC’s security clearance, we will provide a documented pack for the option PwC chooses", "Security clearance before work starts");
    const items = [
      ["LuNetwork", "Architecture and data flow", "Diagrams for the chosen option: components, network zones, ports, and every data flow with its encryption"],
      ["LuMapPin", "Data residency statement", "Where each kind of data is processed and stored, retention periods, and deletion on exit"],
      ["LuShieldCheck", "Security controls matrix", "Identity, access, encryption, keys, logging and monitoring, mapped to ISO 27001 Annex A and SOC 2 criteria"],
      ["LuBrainCircuit", "AI governance", "Model used and where it runs, no training on PwC data, guardrails, prompt-injection defences, AI logging"],
      ["LuBug", "Testing evidence", "Latest penetration test summary, vulnerability management, and support for PwC’s own VAPT"],
      ["LuKeyRound", "Access and support", "Who at Appinventiv can access what, how access is granted (PIM), and how sessions are recorded"],
      ["LuSiren", "Incident and continuity", "Incident response and breach notification under PDPA, BCP and DR plan, test results"],
      ["LuFileText", "Contracts", "Data processing agreement, subprocessors (Microsoft Azure), exit and data return plan"],
    ];
    for (let i = 0; i < items.length; i++) {
      const c = i % 2, r = Math.floor(i / 2);
      await card(s, MX + c * 6.18, 1.68 + r * 1.2, 5.95, 1.08, { icon: items[i][0], iconInline: true, title: items[i][1], body: items[i][2], fs: 10.5, tfs: 12.5, flat: true });
    }
    note("Security clearance pack: confirm which documents exist today (pen-test report, SOC 2/ISO certificates or only control mappings, DPA template, subprocessor list). The architecture document maps controls to SOC 2 but does not state certification: do not claim certification.");
  }

  {
    const s = content("04  Technical  ·  Reference design", "The reference design behind all three options: the same building blocks, run by Appinventiv or by PwC");
    const rows = [
      ["Building block", "Option 1: we host", "Option 2: we host, data in PwC", "Option 3: PwC hosts"],
      ["Network zones, edge and firewalls", "Our dedicated environment", "Our environment, private link to PwC", "PwC’s Azure"],
      ["Application, workers and workflow engine", "Our environment", "Our environment", "PwC’s Azure"],
      ["Private AI model on H100 GPUs", "Our environment", "Our environment", "PwC’s Azure"],
      ["Database, documents, vectors and audit log", "Our environment", "PwC’s Azure", "PwC’s Azure"],
      ["Security controls, DR and operations", "Run by Appinventiv", "Shared: we run the platform, PwC its data stores", "Run by PwC IT, supported by Appinventiv"],
    ];
    table(s, rows, MX, 1.72, CW, [3.53, 2.8, 3.0, 2.8], { fs: 11.5, rowH: 0.5 });
    s.addText("The following slides describe the reference design as written for a deployment inside PwC (sizing, servers, AI model hosting, network, security, DR, operations and bill of materials). Where they say “PwC’s network” or “PwC’s hardware”, read the hosting environment of the option chosen.", { x: MX, y: 5.0, w: CW, h: 0.9, fontSize: 12, color: GREY, margin: 0, valign: "top", isTextBox: true });
  }


  // Architecture
  {
    const s = content("04  Technical  ·  Architecture", "Four network zones: users reach only the edge, and prompts and data never leave PwC’s network", "High-level architecture");
    s0 = s;
    const X = MX, Wd = 8.3;
    comp(X, 1.68, 3.9, 0.5, "600 PwC users", "Browser, Teams, email, voice");
    comp(X + 4.4, 1.68, 3.9, 0.5, "PwC identity provider", "SSO through OIDC or SAML, with MFA");
    arrow(s, X + 3.92, 1.93, X + 4.38, 1.93, HEX.grey, 1);
    arrow(s, X + 1.95, 2.2, X + 1.95, 2.36, HEX.grey, 1.25);
    zone(X, 2.38, Wd, 0.72, "Edge (DMZ)", "HTTPS 443 only");
    comp(X + 1.6, 2.65, 5.1, 0.38, "Load balancers and web application firewall", "TLS 1.3 termination, OWASP rules, health checks");
    zone(X, 3.2, Wd, 1.32, "Application zone", "2 application and 2 worker servers");
    const ap = [["Web app", "Next.js"], ["API", "Fastify; agents use it too"], ["Voice gateway", "Calls"], ["Workflow engine", "Stages and rules"], ["Worker", "Agents and scheduled jobs"], ["OCR", "Scans to text"]];
    ap.forEach((c, i) => comp(X + 0.15 + (i % 3) * 2.72, 3.48 + Math.floor(i / 3) * 0.5, 2.55, 0.44, c[0], c[1]));
    zone(X, 4.62, Wd, 0.82, "Data zone", "no internet access");
    [["PostgreSQL 16", "3 nodes; row-level security; vectors"], ["Redis 7", "Queues and cache; 3 nodes"], ["Object storage", "Documents and exports; 4 nodes"]].forEach((c, i) => comp(X + 0.15 + i * 2.72, 4.9, 2.55, 0.48, c[0], c[1]));
    zone(X, 5.54, Wd, 0.82, "AI zone", "no internet access");
    comp(X + 0.15, 5.82, 4.0, 0.48, "AI model, about 50B parameters", "4 replicas on 2 servers, each 4 × H100 80 GB", true);
    comp(X + 4.3, 5.82, 3.85, 0.48, "AI services", "Embeddings, reranker, speech · 2 × L40S");
    s.addText("DR site, at least 100 km away: database replica, storage copies, AI model at half capacity  ·  RTO 4 h  ·  RPO 15 min", { shape: pres.shapes.RECTANGLE, x: X, y: 6.44, w: Wd, h: 0.36, fill: { color: WHITE }, line: { color: HEX.mute, width: 0.75, dashType: "dash" }, fontSize: 9.5, color: GREY, margin: 5, valign: "middle", isTextBox: true });
    s.addShape(pres.shapes.RECTANGLE, { x: 9.15, y: 1.68, w: 3.58, h: 5.12, fill: { color: INK }, line: { color: INK } });
    const pts = [
      "Users sign in through PwC’s identity provider and reach only the load balancers.",
      "The database and the AI model can be reached only from the application zone; the data and AI zones have no internet access.",
      "Agents call the same API as people, so they pass the same permission and audit checks.",
      "Every tier has at least two members: losing one server does not stop the service.",
      "The same architecture runs in PwC’s Azure (option 3) or in Appinventiv’s dedicated Singapore environment (options 1 and 2).",
    ];
    s.addText([{ text: "Design points", options: { bold: true, fontSize: 14, color: WHITE, breakLine: true } }].concat(pts.map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < pts.length - 1, paraSpaceBefore: 7 } }))),
      { x: 9.38, y: 1.85, w: 3.15, h: 4.85, fontSize: 11, color: "DCE6FF", margin: 0, valign: "top", isTextBox: true });
  }

  // Sizing assumptions
  {
    const s = content("04  Technical  ·  Sizing", "Sized for 600 named users and 250 at peak, as a starting point confirmed by a load test before go-live", "Sizing for 600 users");
    const rows = [
      ["Item", "Assumption"],
      ["Named users", "600"],
      ["Peak concurrent users", "250 (about 40% of named users)"],
      ["Peak AI requests in flight", "60 (chat, drafting and agent runs together)"],
      ["AI output at peak", "About 2,500 tokens a second"],
      ["Data in year 1", "1 TB database, 5 TB documents"],
      ["Hosting", "PwC data centre or private cloud"],
      ["Recovery point objective (RPO)", "15 minutes"],
      ["Recovery time objective (RTO)", "4 hours for full service; AI model at reduced capacity"],
      ["Availability target", "99.9% a month at the primary site"],
    ];
    table(s, rows, MX, 1.72, 6.6, [2.8, 3.8], { fs: 11, rowH: 0.43 });
    s.addText("Peak figures assume about one request every 2 minutes per active user, averaging 600 output tokens, plus background agent work of the same size.", { x: MX, y: 6.15, w: 6.6, h: 0.5, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    const why = [
      ["LuServer", "Application and worker servers", "2 × 16 vCPU leaves each server able to carry all 250 concurrent users alone. OCR and the workflow engine, the heaviest CPU users, sit on the worker servers, apart from the user-facing tier."],
      ["LuDatabase", "Database", "128 GB of RAM keeps the working set of a 1 TB database and its vector indexes in memory. A synchronous standby gives zero data loss within the site."],
      ["LuCpu", "AI model servers", "4 replicas cover a peak need of about 2, so losing a whole GPU server halves capacity without stopping the service."],
    ];
    for (let i = 0; i < why.length; i++) await card(s, 7.45, 1.72 + i * 1.6, 5.28, 1.48, { icon: why[i][0], iconInline: true, title: why[i][1], body: why[i][2], fs: 10.5, tfs: 12.5 });
  }

  // Server sizing
  {
    const s = content("04  Technical  ·  Servers", "The primary site runs on 22 machines, including 3 GPU servers; no tier depends on a single server", "Servers and GPUs");
    const rows = [
      ["Tier", "Count", "vCPU", "RAM", "Storage", "Runs"],
      ["Load balancer and WAF", "2 (active/standby)", "4", "8 GB", "100 GB", "TLS termination, web application firewall, routing"],
      ["Application server", "2", "16", "64 GB", "200 GB SSD", "Web (Next.js), API (Fastify), voice gateway"],
      ["Worker server", "2", "16", "64 GB", "200 GB SSD", "Agent and job worker, workflow engine, OCR"],
      ["Database server", "3 (Patroni: primary, sync standby, async replica)", "16", "128 GB", "2 TB NVMe, RAID 10", "PostgreSQL 16 with pgvector"],
      ["Cache and queue", "3", "4", "16 GB", "100 GB SSD", "Redis 7 with Sentinel"],
      ["Object storage", "4 nodes, or an existing S3-compatible store", "8", "32 GB", "4 × 4 TB each, erasure coded", "Documents, exports, model files"],
      [{ text: "AI model server", options: { bold: true, color: DEEP } }, "2", "64 cores", "1 TB", "2 × 3.84 TB NVMe", "4 × NVIDIA H100 80 GB each"],
      ["AI services server", "1", "32 cores", "256 GB", "2 TB NVMe", "2 × NVIDIA L40S 48 GB: embeddings, reranker, speech"],
      ["Management", "3 VMs", "8", "32 GB", "500 GB", "Bastion, monitoring and logs, CI runner, image registry"],
    ];
    table(s, rows, MX, 1.72, CW, [2.1, 2.6, 0.9, 0.85, 1.9, 3.78], { fs: 10.5, rowH: 0.46 });
    s.addText("15 virtual machines, 4 object storage nodes, 2 GPU servers for the AI model and 1 GPU server for supporting AI services. DR, UAT and development are listed in the bill of materials.", { x: MX, y: 6.45, w: CW, h: 0.4, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // AI model hosting
  {
    const s = content("04  Technical  ·  AI model", "The AI model runs privately on PwC’s hardware: four replicas on H100 GPUs, behind an internal gateway", "LLM hosting and GPUs");
    const rows = [
      ["Setting", "Choice", "Reason"],
      ["Model", "Lira LLM (about 50B parameters, fine-tuned) or an open-source model on the same hardware", "Private; weights held only on PwC hardware"],
      ["Precision", "FP8 weights and KV cache", "About 50 GB of weights instead of 100 GB, little quality loss"],
      ["GPUs per replica", "2 × H100 80 GB, tensor parallel", "160 GB: 50 GB weights leaves about 100 GB for KV cache"],
      ["Replicas", "4 (2 per server)", "Peak need is about 2; the rest covers a lost server and growth"],
      ["Serving engine", "TensorRT, OpenAI-compatible API", "Lira Unity connects to it without code changes"],
      ["Context length", "32,000 tokens", "Long documents and agent histories"],
      ["Concurrency", "16–24 streams per replica at 25–40 tokens a second", "Estimate; confirmed by the load test"],
      ["Routing", "Least-busy routing through an internal gateway", "Spreads load; drains a replica for upgrades"],
    ];
    table(s, rows, MX, 1.72, 8.2, [1.55, 3.55, 3.1], { fs: 10, rowH: 0.47 });
    const side = [
      ["Supporting models", "Embeddings and reranker for document search, on a separate L40S server. Vectors sit in PostgreSQL, so row-level security filters search results by department."],
      ["Lower-cost start", "4 × L40S 48 GB per replica also fits the model at about half the throughput; it needs about twice the GPUs for the same peak."],
      ["Model supply chain", "Model files arrive with a SHA-256 checksum and signature, are checked before loading and stored read-only. A new version is tested in UAT, then rolled out one replica at a time."],
    ];
    side.forEach((t, i) => s.addText([{ text: t[0], options: { bold: true, color: INK, breakLine: true } }, { text: t[1], options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: 9.0, y: 1.72 + i * 1.6, w: 3.73, h: 1.48, fill: { color: TINT }, line: { color: TINT }, fontSize: 10.5, margin: 8, valign: "top", isTextBox: true }));
    s.addText("The choice of model (Lira LLM or an open-source model) does not change the set-up effort or our price.", { x: MX, y: 6.35, w: 8.2, h: 0.4, fontSize: 11, bold: true, color: DEEP, margin: 0, isTextBox: true });
  }

  // Network and deployment
  {
    const s = content("04  Technical  ·  Network and deployment", "Five network zones with deny-by-default firewalls; services ship as signed containers through UAT to production", "Network, deployment and environments");
    const rows = [
      ["Zone", "Contains", "Accepts traffic from", "Internet egress"],
      ["Edge (DMZ)", "Load balancers, WAF", "Users on 443 (HTTPS)", "None"],
      ["Application", "Application and worker servers", "Edge on 3000 and 4000; voice carrier on 8090", "Only named providers via an egress proxy, if used"],
      ["Data", "PostgreSQL, Redis, object storage", "Application zone on 5432, 6379, 9000", "None"],
      ["AI", "AI model and AI services servers", "Application zone on 8000 and AI service ports", "None"],
      ["Management", "Bastion, monitoring, CI runner, registry", "Administrators through VPN with MFA", "Package and patch mirrors only"],
    ];
    table(s, rows, MX, 1.72, 7.6, [1.3, 2.25, 2.25, 1.8], { fs: 10, rowH: 0.5 });
    s.addText([
      { text: "Deployment", options: { bold: true, fontSize: 13, color: INK, breakLine: true } },
      { text: "Each service is a container image, built and scanned in CI, signed and pushed to the private registry", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 5 } },
      { text: "Docker Compose per server, or PwC’s Kubernetes platform if it already runs one", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Releases tag images and the database schema version; a rollback script returns to the previous version after a backup", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Database migrations are plain SQL, each with a tested rollback", options: { bullet: { indent: 12 }, paraSpaceBefore: 4 } },
    ], { x: 8.5, y: 1.72, w: 4.23, h: 3.1, fontSize: 11, color: GREY, margin: 0, valign: "top", isTextBox: true });
    const env = [["Production", "Live service, 600 users"], ["DR", "Warm standby at a second site"], ["UAT", "Acceptance, model upgrades, load tests"], ["Development", "Build and test; no production data"]];
    env.forEach((e, i) => s.addText([{ text: e[0], options: { bold: true, color: INK, breakLine: true } }, { text: e[1], options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: MX + i * 3.07, y: 5.15, w: 2.92, h: 0.8, fill: { color: TINT }, line: { color: TINT }, fontSize: 10.5, margin: 7, valign: "middle", isTextBox: true }));
    s.addText("Inside the application zone, the workflow engine and OCR accept calls only from the API and worker. All traffic between zones passes a firewall with deny-by-default rules.", { x: MX, y: 6.15, w: CW, h: 0.45, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Security: identity and data
  {
    const s = content("04  Technical  ·  Security", "Security works in layers: identity and roles in the application, encryption and segmentation in the infrastructure", "Security standards");
    const rows = [
      ["Control", "How it works", "Source"],
      ["Single sign-on", "OIDC with PKCE, or SAML with signed assertions; Entra ID, Okta or ADFS", SRC("Built in")],
      ["Multi-factor authentication", "Through the identity provider; TOTP can be required for local admins", SRC("Built in")],
      ["Sessions and sign-in", "12-hour limit, idle timeout, optional IP allowlist; 5 failed sign-ins pause the account", SRC("Built in")],
      ["Roles and data separation", "Roles scoped to departments; PostgreSQL row-level security on every table", SRC("Built in")],
      ["Joiners and leavers", "Disabling a user ends their sessions at once", SRC("Built in")],
      ["Administrator access", "VPN with MFA, then a bastion host; sessions recorded", SRC("Deployment")],
      ["Encryption in transit", "TLS 1.2/1.3 at the load balancer; TLS between zones", SRC("Deployment")],
      ["Encryption at rest", "Encrypted disks on all servers; object storage encrypted per bucket", SRC("Deployment")],
      ["Stored credentials and keys", "Secrets encrypted with AES-256-GCM; master key in HashiCorp Vault or an HSM", SRC("Built in")],
      ["Sensitive fields", "Tagged by sensitivity; masked in logs, events and webhooks", SRC("Built in")],
      ["Data residency", "All data, prompts, vectors and model weights stay in PwC’s two sites", SRC("Deployment")],
    ];
    table(s, rows, MX, 1.72, CW, [2.9, 7.83, 1.4], { fs: 10, rowH: 0.38 });
    s.addText("Built in: already part of Lira Unity.   Deployment: set up as part of this project.", { x: MX, y: 6.42, w: CW, h: 0.3, fontSize: 10.5, color: GREY, margin: 0, isTextBox: true });
  }

  // Security: AI, application, audit, compliance
  {
    const s = content("04  Technical  ·  AI security and compliance", "The AI is fenced in: private, permission-aware, approval-gated and logged; controls map to SOC 2, ISO 27001 and PDPA", "Guardrails, security and compliance");
    const ai = [
      ["LuLock", "Private model", "No prompt, document or answer leaves the network. The AI zone has no internet access."],
      ["LuSearchCheck", "Retrieval within permissions", "Document search runs through row-level security, so answers draw only on records the user may see."],
      ["LuUserCheck", "Approval before action", "Actions marked “requires approval” wait for a person. Agents have stated limits on what they may read, write and send."],
      ["LuShieldAlert", "Prompt-injection defences", "Text from documents and emails is treated as data, not instructions. Tool calls are checked against the agent’s allowed actions."],
      ["LuHistory", "Logging", "Prompts and responses are logged with the user and agent, kept 90 days by default, with sensitive fields masked."],
      ["LuFileCheck", "Append-only audit", "Sign-ins, role changes, approvals, exports and deletions; a database trigger refuses edits. Forwarded to PwC’s SIEM."],
    ];
    for (let i = 0; i < ai.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      await card(s, MX + c * 2.75, 1.72 + r * 2.05, 2.62, 1.92, { icon: ai[i][0], iconInline: true, title: ai[i][1], body: ai[i][2], fs: 10, tfs: 12 });
    }
    s.addShape(pres.shapes.RECTANGLE, { x: 8.95, y: 1.72, w: 3.78, h: 3.97, fill: { color: INK }, line: { color: INK } });
    s.addText([
      { text: "Compliance", options: { bold: true, fontSize: 14, color: WHITE, breakLine: true } },
      { text: "Built-in controls are mapped to SOC 2 (Security, Availability, Confidentiality).", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 7 } },
      { text: "The deployment closes the remaining items: off-host backups, restore tests, TLS termination and on-call alerting.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "The same controls support ISO 27001 Annex A and Singapore’s PDPA.", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Platform: security headers, signed webhooks, WAF, CIS-hardened servers, scanned and signed images.", options: { bullet: { indent: 12 }, paraSpaceBefore: 4 } },
    ], { x: 9.17, y: 1.88, w: 3.38, h: 3.7, fontSize: 11, color: "DCE6FF", margin: 0, valign: "top", isTextBox: true });
    s.addText("Third-party VAPT and PwC’s own security review are run before go-live (see assumptions in section 07).", { x: MX, y: 6.0, w: CW, h: 0.4, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Disaster recovery
  {
    const s = content("04  Technical  ·  Disaster recovery", "A warm-standby site at least 100 km away takes over within 4 hours, losing at most 15 minutes of data", "DR and business continuity");
    const rows = [
      ["Tier", "DR size", "State before a disaster", "How data gets there"],
      ["Load balancer and WAF", "2", "Running; no traffic", "Configuration kept in Git"],
      ["Application and worker", "1 + 1", "Same image versions; no traffic", "Images replicated from the registry"],
      ["Database", "2", "Streaming replica, read-only", "Asynchronous replication, usually seconds behind"],
      ["Redis", "1", "Running, empty", "Not replicated; jobs rebuilt from the database"],
      ["Object storage", "4 nodes", "Receiving copies", "Bucket replication, within minutes"],
      ["AI model", "1 server (2 replicas)", "Model loaded and warm", "Model files copied on each release"],
      ["Backups", "Immutable copies at both sites", "—", "Nightly full plus continuous WAL; kept 35 days"],
    ];
    table(s, rows, MX, 1.72, 7.75, [1.85, 1.7, 1.95, 2.25], { fs: 10, rowH: 0.47 });
    s.addText([
      { text: "Failover runbook", options: { bold: true, fontSize: 13, color: INK, breakLine: true } },
      ...["Incident lead declares the disaster and approves failover", "Stop writes at the primary if still reachable", "Promote the DR database; record the last replicated transaction", "Start the application in active mode against it", "Check health, including a test request to the AI model", "Switch DNS or the global load balancer", "Tell users what, if anything, needs re-entering"].map((t, j, arr) => ({ text: t, options: { bullet: { type: "number" }, breakLine: j < arr.length - 1, paraSpaceBefore: 3 } })),
    ], { x: 8.65, y: 1.72, w: 4.08, h: 3.4, fontSize: 10.5, color: GREY, margin: 0, valign: "top", isTextBox: true });
    s.addText([{ text: "Testing  ", options: { bold: true, color: INK } }, { text: "monthly restore into UAT · quarterly failover rehearsal · yearly live failover for 4 hours · rollback drill on every release", options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: 8.65, y: 5.25, w: 4.08, h: 0.95, fill: { color: TINT }, line: { color: TINT }, fontSize: 10.5, margin: 8, valign: "middle", isTextBox: true });
    s.addText("The link between sites needs about 200 Mbit/s with latency under 50 ms. Failback follows the same steps in reverse, in a quiet period.", { x: MX, y: 6.35, w: CW, h: 0.4, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  // Operations
  {
    const s = content("04  Technical  ·  Operations", "Monitored around the clock: an alert reaches the on-call engineer within 5 minutes of any tier failing", "Monitoring, backup and support");
    const rows = [
      ["Area", "Tooling", "What is watched or done"],
      ["Metrics and alerts", "Prometheus, Grafana, Alertmanager", "Server health, API latency and errors, queue depth, replication lag, GPU use, AI tokens a second and time to first token"],
      ["Logs", "Loki or PwC’s ELK stack, forwarded to the SIEM", "Structured logs from every service; audit log export"],
      ["Health checks", "Load balancer probes every 10 s", "Takes a failed server out of rotation"],
      ["Backups", "pgBackRest nightly full and continuous WAL; storage versioning", "Kept 35 days; copied to the DR site; write-once"],
      ["Patching", "Monthly window; critical patches within 72 hours", "One server of each pair at a time, so the service stays up"],
      ["Capacity", "Monthly review", "Add an AI model replica when GPU use stays over 70% at peak or time to first token passes 2 s"],
      ["Load test", "Before go-live and after each major release", "Built-in load test plus an AI test at 60 concurrent requests"],
    ];
    table(s, rows, MX, 1.72, CW, [2.1, 4.2, 5.83], { fs: 10.5, rowH: 0.5 });
    s.addText([{ text: "Support model  ", options: { bold: true, color: INK } }, { text: "PwC’s IT team runs the infrastructure when PwC hosts (level 1). Appinventiv supports the application and the AI model (levels 2 and 3), with remote access through the bastion only when PwC grants it. In When Appinventiv hosts (options 1 and 2), Appinventiv runs all levels.", options: { color: GREY } }],
      { x: MX, y: 5.95, w: CW, h: 0.75, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  // Bill of materials and open decisions
  {
    const s = content("04  Technical  ·  Bill of materials", "Across both sites: 16 H100 GPUs, 4 L40S GPUs and about 25 virtual machines; GPUs are the main cost and longest lead time", "Infrastructure required");
    const rows = [
      ["Item", "Primary", "DR", "Total"],
      ["GPU server, 4 × H100 80 GB, 1 TB RAM", "2", "1", "3 (12 H100)"],
      ["GPU server, 2 × L40S 48 GB, 256 GB RAM", "1", "1", "2 (4 L40S)"],
      ["Database server, 16 vCPU, 128 GB, 2 TB NVMe", "3", "2", "5"],
      ["Application VM, 16 vCPU, 64 GB", "2", "1", "3"],
      ["Worker VM, 16 vCPU, 64 GB", "2", "1", "3"],
      ["Redis VM, 4 vCPU, 16 GB", "3", "1", "4"],
      ["Load balancer and WAF", "2", "2", "4"],
      ["Object storage node, 4 × 4 TB", "4", "4", "8"],
      ["Management VM, 8 vCPU, 32 GB", "3", "1", "4"],
      ["UAT and development", "3 VMs, 1 GPU server (4 × H100)", "—", "3 VMs, 1 GPU server"],
    ];
    table(s, rows, MX, 1.72, 7.6, [3.6, 1.6, 0.8, 1.6], { fs: 10.5, rowH: 0.42 });
    s.addText("With the UAT GPU server, the total is 16 H100 GPUs. When Appinventiv hosts (options 1 and 2), these are provided within its fee.", { x: MX, y: 6.4, w: 7.6, h: 0.35, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    const od = ["Hosting: PwC data centres, or a private cloud with GPUs in Singapore", "GPUs: H100 as sized, or L40S for a lower start at about half the AI throughput", "Orchestration: Docker Compose per server, or PwC’s Kubernetes", "Identity provider: Entra ID, Okta or ADFS", "Key management: existing HSM, or HashiCorp Vault", "DR site location; whether RTO 4 h and RPO 15 min meet PwC’s continuity policy", "Retention of AI prompts and responses: 90 days proposed", "Load-test results before GPUs are ordered"];
    s.addShape(pres.shapes.RECTANGLE, { x: 8.5, y: 1.72, w: 4.23, h: 5.05, fill: { color: TINT }, line: { color: TINT } });
    s.addText([{ text: "Decisions for PwC (in discovery)", options: { bold: true, fontSize: 13, color: INK, breakLine: true } }].concat(od.map((t, j) => ({ text: t, options: { bullet: { code: "2610" }, breakLine: j < od.length - 1, paraSpaceBefore: 5 } }))),
      { x: 8.7, y: 1.88, w: 3.88, h: 4.8, fontSize: 10.5, color: INK, margin: 0, valign: "top", isTextBox: true });
  }

  // ======================= 05 DELIVERY APPROACH =======================
  section("05 Delivery approach");
  divider("05", "Delivery approach", "The demo shows the core flow. Discovery configures the rest for PwC, then we build, migrate, pilot and roll out.");

  {
    const s = content("05  Delivery  ·  Discovery", "The demo proves the core flow; everything else is configured or confirmed in discovery, once the project is signed", "What was shown vs what comes next");
    const cols = [
      ["D", "In the demo today", ["Firm, department and user set-up", "Client onboarding with engagement team", "Five-stage IRAS workflow with SLAs", "Rules, including the daily deadline watch", "Three agents with run logs and autonomy levels", "Placeholders and engagement-leader sign-off", "Client approval and change request on a private page", "Version history and append-only audit", "AI provider per department"]],
      ["P", "Configured for PwC in discovery", ["PwC roles, permission matrix and escalation ladder", "Optional department-head approval", "Mailbox pick-up rules and schedules", "SharePoint, Microsoft 365, SSO and Teams connectors", "Completeness check agent", "Other letter types and dashboards", "Access-aware chat; data flow and retention", "Migration of 7 years through Migration Hub"]],
      ["X", "Confirmed in discovery", ["YA parameter tables", "Leave delegation and bulk reassignment", "Restricted-client walls", "Client OTP, expiring links, portal, e-signature", "Client document requests", "Chat to connect", "Post and myTax Portal intake", "Quality and Risk sampling"]],
    ];
    for (let i = 0; i < 3; i++) {
      const x = MX + i * 4.1, w = 3.93, k = cols[i][0];
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w, h: 4.2, fill: { color: TINT }, line: { color: TINT } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w, h: 0.08, fill: { color: LEVELS[k].fill }, line: { color: LEVELS[k].fill } });
      level(s, x + 0.22, 1.95, k);
      s.addText(cols[i][1], { x: x + 0.22, y: 2.26, w: w - 0.4, h: 0.4, fontSize: 15, bold: true, color: INK, margin: 0, valign: "middle", isTextBox: true });
      s.addText(cols[i][2].map((t, j) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: j < cols[i][2].length - 1, paraSpaceAfter: 3 } })),
        { x: x + 0.22, y: 2.75, w: w - 0.4, h: 3.1, fontSize: 11.5, color: INK, margin: 0, valign: "top", isTextBox: true });
    }
    s.addText([{ text: "Why not demo everything now?  ", options: { bold: true, color: INK } }, { text: "Configuring every item against PwC’s own roles, systems and data needs PwC’s input and is real implementation work. Discovery does it properly. Each proposed item ends as configuration, a small build or out of scope, and any price impact is agreed before the build starts.", options: { color: GREY } }],
      { x: MX, y: 6.05, w: CW, h: 0.75, fontSize: 11.5, margin: 0, valign: "top", isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Discovery", "Discovery phase: [ ] weeks of workshops that end in a signed configuration specification and a fixed build scope");
    const ws = [
      ["Roles and access", "Personas, permission matrix, department and engagement walls, restricted clients"],
      ["Workflow and approvals", "Stages, SLAs, department-head approval rules, escalation ladder, leave and reassignment"],
      ["Letters and agents", "Letter types, mailbox pick-up rules, agent playbooks, completeness check, reply templates"],
      ["Client experience", "Approval page, OTP and link expiry, e-signature, document requests, branded notifications"],
      ["Integration and security", "Mailbox, DMS, SSO, Teams, AI model choice, hosting model, security review inputs"],
      ["Data and reporting", "Migration sources and volumes, retention and legal hold, dashboards and KPIs, pilot baseline"],
    ];
    s.addText("Workshops", { x: MX, y: 1.7, w: 7.4, h: 0.35, fontSize: 14, bold: true, color: INK, margin: 0, isTextBox: true });
    ws.forEach((w0, i) => {
      const c = i % 2, r = Math.floor(i / 2), x = MX + c * 3.75, y = 2.1 + r * 1.35;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.6, h: 1.22, fill: { color: TINT }, line: { color: TINT } });
      s.addText([{ text: w0[0], options: { bold: true, fontSize: 13, color: INK, breakLine: true } }, { text: w0[1], options: { fontSize: 11, color: GREY } }],
        { x: x + 0.18, y: y + 0.1, w: 3.25, h: 1.05, margin: 0, valign: "top", isTextBox: true });
    });
    s.addShape(pres.shapes.RECTANGLE, { x: 8.3, y: 1.7, w: 4.43, h: 4.75, fill: { color: INK }, line: { color: INK } });
    s.addText([
      { text: "Outputs", options: { bold: true, fontSize: 14, color: WHITE, breakLine: true } },
      { text: "Signed configuration specification", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 8 } },
      { text: "Every proposed item resolved: configuration, small build or out of scope", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Integration and migration designs", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Fixed build scope, plan and price", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "Pilot department, success measures and baseline", options: { bullet: { indent: 12 }, breakLine: true, paraSpaceBefore: 4 } },
      { text: "From PwC", options: { bold: true, fontSize: 14, color: WHITE, breakLine: true, paraSpaceBefore: 14 } },
      { text: "Tax, Risk and IT owners for each workshop; sample (masked) letters; access to test mailbox and DMS", options: { bullet: { indent: 12 }, paraSpaceBefore: 8 } },
    ], { x: 8.55, y: 1.88, w: 3.95, h: 4.45, fontSize: 11.5, color: "DCE6FF", margin: 0, valign: "top", isTextBox: true });
    s.addText("Discovery is a priced line item in all three hosting options (section 07).", { x: MX, y: 6.25, w: 7.4, h: 0.3, fontSize: 11, italic: true, color: DEEP, margin: 0, isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Implementation", "Implementation runs in six phases, from discovery to rollout for 600 users, with a pilot before scale");
    const ph = [
      ["Discovery", 0, 2, "Configuration spec; fixed scope"],
      ["Configure and integrate", 2, 3, "Workflows, agents, rules, roles; mailbox, DMS, SSO"],
      ["Migrate", 3, 3, "History read-only first, then active records"],
      ["Test (SIT and UAT)", 5, 2, "PwC UAT sign-off; security review"],
      ["Pilot: one department", 7, 2, "Live letters; measures against baseline"],
      ["Rollout and hypercare", 9, 3, "Department waves to 600 users; hypercare"],
    ];
    const x0 = MX + 3.2, unit = (CW - 3.2) / 12;
    for (let m = 0; m < 12; m++) {
      s.addText("P" + (m + 1), { x: x0 + m * unit, y: 1.7, w: unit, h: 0.3, fontSize: 9.5, color: HEX.mute, align: "center", margin: 0, isTextBox: true });
      s.addShape(pres.shapes.LINE, { x: x0 + m * unit, y: 2.0, w: 0, h: 3.95, line: { color: HEX.line, width: 0.5 } });
    }
    ph.forEach((p, i) => {
      const y = 2.1 + i * 0.64;
      s.addText(p[0], { x: MX, y, w: 3.1, h: 0.5, fontSize: 12.5, bold: true, color: INK, margin: 0, valign: "middle", isTextBox: true });
      s.addText(p[3], { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, x: x0 + p[1] * unit, y: y + 0.04, w: p[2] * unit, h: 0.42, fill: { color: i === 0 ? INK : (i === 4 ? GREEN : BLUE) }, line: { color: WHITE }, color: WHITE, fontSize: 9.5, valign: "middle", margin: 5, isTextBox: true });
    });
    s.addText("P = period of [ ] weeks. Bars show sequence and overlap only; durations are set at the end of discovery.", { x: MX, y: 6.05, w: CW, h: 0.3, fontSize: 10.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    s.addText([{ text: "Go / no-go gates:  ", options: { bold: true, color: INK } }, { text: "configuration spec signed  ·  UAT and security sign-off  ·  pilot measures met  ·  each rollout wave", options: { color: GREY } }],
      { x: MX, y: 6.4, w: CW, h: 0.35, fontSize: 11.5, margin: 0, isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Responsibilities", "RACI: who is responsible for each part of the programme");
    const R = "R", A = "A", Cc = "C", I = "I";
    const rows = [
      ["Activity", "PwC Tax", "PwC Risk", "PwC IT and Security", "Appinventiv"],
      ["Programme management and reporting", I, I, I, "A / R"],
      ["Discovery workshops and configuration spec", "A", Cc, Cc, "R"],
      ["Workflow, rules, roles and agent configuration", Cc, Cc, I, "A / R"],
      ["Tax content: reply templates, YA parameters, positions", "A / R", Cc, I, Cc],
      ["Integrations: mailbox, DMS, SSO, Teams", I, I, "A", "R"],
      ["Infrastructure and hosting (option 3, PwC hosts)", I, I, "A / R", Cc],
      ["Infrastructure and hosting (options 1 and 2, Appinventiv hosts)", I, I, Cc, "A / R"],
      ["Platform and AI model: releases, fixes, patches", I, I, I, "A / R"],
      ["Data migration: extracts and reconciliation sign-off", "A", Cc, "R", "R"],
      ["Security review and VAPT", I, Cc, "A", "R"],
      ["UAT and pilot", "A / R", Cc, Cc, "R"],
      ["Training and change management", "A", I, I, "R"],
    ];
    table(s, rows, MX, 1.72, CW, [4.73, 1.6, 1.6, 2.1, 2.1], { fs: 10.5, center: true, rowH: 0.36 });
    s.addText("R  responsible     A  accountable     C  consulted     I  informed", { x: MX, y: 6.5, w: 8, h: 0.3, fontSize: 10.5, color: GREY, margin: 0, isTextBox: true });
    note("RACI is a draft: confirm PwC owner groups.");
  }

  {
    const s = content("05  Delivery  ·  One partner", "One partner, one contract: Appinventiv is accountable for the whole solution, end to end");
    const it = [
      ["LuLayers", "Platform and AI model", "Lira Unity, the AI model and their releases, patches and fixes"],
      ["LuWorkflow", "Configuration", "Workflows, agents, rules, roles and letter types, set up for PwC"],
      ["LuPlug", "Integration", "Mailbox, DMS, SSO, Teams and other systems PwC chooses"],
      ["LuDatabase", "Data migration", "7 years of compliance records, reconciled and signed off"],
      ["LuServer", "Hosting and operations", "Support when PwC hosts, or the full hosted service in options 1 and 2"],
      ["LuShieldCheck", "Security", "Security controls, VAPT support and audit evidence"],
      ["LuGraduationCap", "Adoption", "Training, change management, pilot and hypercare"],
      ["LuLifeBuoy", "Support", "Application and AI model support (levels 2 and 3) with agreed SLAs"],
    ];
    for (let i = 0; i < it.length; i++) {
      const c = i % 4, r = Math.floor(i / 4);
      await card(s, MX + c * 3.07, 1.72 + r * 2.2, 2.92, 2.02, { icon: it[i][0], title: it[i][1], body: it[i][2], fs: 11.5, tfs: 13.5 });
    }
    s.addText("PwC contracts with Appinventiv and has one team, one plan and one escalation path for everything in this proposal.", { x: MX, y: 6.3, w: CW, h: 0.4, fontSize: 12.5, bold: true, color: DEEP, margin: 0, isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Support", "Support model: tiered support with defined response and resolution times (to be completed)");
    const tiers = [
      ["L1", "PwC service desk and IT", "Access requests, how-to questions and the infrastructure (option 3); logs tickets"],
      ["L2", "Appinventiv application support", "Configuration issues, workflow and agent behaviour, integrations, data fixes"],
      ["L3", "Appinventiv platform engineering", "Platform defects, AI model issues, releases and security patches; remote access only through the bastion when PwC grants it"],
    ];
    tiers.forEach((t, i) => {
      const y = 1.75 + i * 1.12;
      s.addText(t[0], { shape: pres.shapes.RECTANGLE, x: MX, y, w: 0.8, h: 0.95, fill: { color: [SKY, BLUE, DEEP][i] }, line: { color: WHITE }, color: WHITE, fontSize: 18, bold: true, align: "center", valign: "middle", margin: 0, isTextBox: true });
      s.addText([{ text: t[1], options: { bold: true, fontSize: 13.5, color: INK, breakLine: true } }, { text: t[2], options: { fontSize: 11.5, color: GREY } }],
        { x: MX + 0.95, y, w: 4.6, h: 0.95, margin: 0, valign: "middle", isTextBox: true });
    });
    const rows = [
      ["Severity", "Example", "Response", "Resolution / workaround"],
      ["P1 Critical", "Platform down; letters cannot be processed", "[ ] h", "[ ] h"],
      ["P2 High", "A stage, agent or integration failing", "[ ] h", "[ ] h"],
      ["P3 Medium", "Feature degraded; workaround exists", "[ ] h", "[ ] days"],
      ["P4 Low", "Question or cosmetic issue", "[ ] days", "Next release"],
    ];
    table(s, rows, 6.65, 1.75, 6.08, [1.3, 2.6, 0.95, 1.23], { fs: 10.5, rowH: 0.5 });
    const extra = [["Availability", "[ ]% monthly (options 1 and 2); hours of cover [ ]"], ["Releases", "[ ] per year, with notes and a test window"], ["Reviews", "Monthly service report; quarterly review"]];
    extra.forEach((e, i) => s.addText([{ text: e[0], options: { bold: true, color: INK, breakLine: true } }, { text: e[1], options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: 6.65 + i * 2.06, y: 4.55, w: 1.96, h: 1.0, fill: { color: TINT }, line: { color: TINT }, fontSize: 10.5, margin: 6, valign: "top", isTextBox: true }));
    s.addText("Support tiers and hours apply to all three options; when PwC hosts, infrastructure support stays with PwC IT.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Risks", "Key risks and how we manage them");
    const rows = [
      ["Risk", "Mitigation", "Owner"],
      ["AI drafts are wrong or incomplete", "Placeholders, completeness check and mandatory human gates; Quality and Risk sampling", "Appinventiv · PwC Risk"],
      ["Confidential data crosses a Chinese wall", "Department and engagement scope, access-aware retrieval, audit of access; tested in UAT", "Appinventiv · PwC Risk"],
      ["Data residency or model hosting not acceptable", "Private model inside PwC’s network; no internet access from the AI zone; Singapore region when Appinventiv hosts", "Appinventiv · PwC IT"],
      ["Migration quality (7 years of records)", "Profiling in discovery; reconciliation counts and samples signed off by PwC", "Appinventiv · PwC Tax"],
      ["Low adoption by teams", "Pilot department, champions, training, tray in daily use, management dashboards", "PwC Tax · Appinventiv"],
      ["Proposed items turn out to need build", "Resolved in discovery with price impact agreed before build", "Appinventiv"],
      ["Integration access delayed", "Access requests raised in discovery; test mailbox and DMS early", "PwC IT"],
      ["IRAS process or format changes", "Configuration change with versioning; no code release needed", "PwC Tax · Appinventiv"],
    ];
    table(s, rows, MX, 1.72, CW, [3.7, 6.2, 2.23], { fs: 11, rowH: 0.5 });
  }

  // ======================= 06 MARKET BENCHMARK =======================
  section("06 Market benchmark");
  divider("06", "Market benchmark", "Lira Unity measured against PwC’s complete requirement and the established products PwC could use instead: what each delivers, what it takes to live with, and what it costs.");

  const OPTS = [
    ["A", "Enterprise workflow platform + custom build", "ServiceNow, Pega, Appian", "Gartner-evaluated workflow and case-management leaders. Strong on process and permissions; the IRAS flow, client sign-off and AI drafting are built on top."],
    ["B", "Microsoft stack + custom build", "Power Platform, Copilot Studio, Azure OpenAI, SharePoint", "Familiar to every PwC user. The flow is assembled across several products and the AI runs in Microsoft’s cloud."],
    ["C", "Tax technology suite", "Thomson Reuters ONESOURCE + CoCounsel, Wolters Kluwer CCH", "Market leaders for tax research, content and compliance. Not built to run a firm’s letter workflow, approvals or client sign-off."],
    ["D", "Lira Unity, delivered by Appinventiv", "Configured for PwC in discovery", "One platform built around agents, approvals and evidence: the IRAS flow is configured, not built, and the AI runs on PwC’s hardware."],
  ];
  const OK = HEX.green, PART = "D99A00", NO = HEX.red;
  const rate = (r, t) => ({ text: [{ text: "● ", options: { color: r === 2 ? OK : (r === 1 ? PART : NO), fontSize: 12 } }, { text: t, options: { color: INK } }] });

  {
    const s = content("06  Market benchmark  ·  Approach", "We benchmarked every realistic way PwC could meet the brief against the complete requirement, not a feature list", "Benchmark against established products");
    for (let i = 0; i < OPTS.length; i++) {
      const y = 1.72 + i * 1.18, me = i === 3;
      s.addShape(pres.shapes.RECTANGLE, { x: MX, y, w: 7.0, h: 1.05, fill: { color: me ? BLUE : TINT }, line: { color: me ? BLUE : TINT } });
      s.addText(OPTS[i][0], { x: MX + 0.15, y: y + 0.17, w: 0.6, h: 0.7, fontFace: "Arial", fontSize: 30, bold: true, color: me ? WHITE : BLUE, margin: 0, valign: "middle", align: "center", isTextBox: true });
      s.addText([
        { text: OPTS[i][1], options: { bold: true, fontSize: 13.5, color: me ? WHITE : INK } },
        { text: "   " + OPTS[i][2], options: { fontSize: 10.5, color: me ? "DCE6FF" : DEEP, bold: true, breakLine: true } },
        { text: OPTS[i][3], options: { fontSize: 11, color: me ? "EEF3FF" : GREY } },
      ], { x: MX + 0.9, y: y + 0.08, w: 5.95, h: 0.9, margin: 0, valign: "middle", isTextBox: true });
    }
    // lenses
    const lx = 8.0, lw = W - MX - lx;
    s.addText("Five value lenses", { x: lx, y: 1.72, w: lw, h: 0.35, fontSize: 15, bold: true, color: INK, margin: 0, isTextBox: true });
    const lenses = [
      ["LuListChecks", "Fit", "How much of PwC’s complete requirement it meets as delivered"],
      ["LuSmile", "Benefit to the work", "Does it make preparers’, managers’ and clients’ work easier"],
      ["LuWrench", "Ease of change and upkeep", "Who changes it each YA, and what breaks on upgrade"],
      ["LuShieldCheck", "Control and confidentiality", "Where the AI runs, Chinese walls, evidence"],
      ["LuWallet", "Cost that makes sense", "Five-year cost, and how predictable it is"],
    ];
    for (let i = 0; i < lenses.length; i++) {
      const y = 2.17 + i * 0.86;
      s.addShape(pres.shapes.OVAL, { x: lx, y, w: 0.5, h: 0.5, fill: { color: TINT }, line: { color: TINT } });
      s.addImage({ data: await icon(lenses[i][0], HEX.blue), x: lx + 0.12, y: y + 0.12, w: 0.26, h: 0.26 });
      s.addText([{ text: lenses[i][1], options: { bold: true, fontSize: 12.5, color: INK, breakLine: true } }, { text: lenses[i][2], options: { fontSize: 10.5, color: GREY } }],
        { x: lx + 0.65, y: y - 0.04, w: lw - 0.65, h: 0.72, margin: 0, valign: "top", isTextBox: true });
    }
    s.addText("Products named are established, analyst-recognised offerings. Assessments are Appinventiv’s, based on public product information as of December 2026, and assume each option is set up to meet PwC’s brief in full.",
      { x: MX, y: 6.45, w: CW, h: 0.4, fontSize: 9.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    note("Benchmark: comparators and ratings are Appinventiv's assessment from public information; review wording with sales/legal before sending.");
  }

  {
    const s = content("06  Market benchmark  ·  Fit", "Against PwC’s complete requirement, only Lira Unity covers the full flow without a custom build", "Benchmark: complete requirement");
    const H = (t) => ({ text: t, options: { align: "center" } });
    const L = (r, t) => { const c = rate(r, t); c.options = { fill: { color: "E3ECFF" } }; return c; };
    const rows = [
      ["PwC requirement", H("A  Workflow platform + build"), H("B  Microsoft stack + build"), H("C  Tax technology suite"), { text: "D  Lira Unity", options: { fill: { color: BLUE }, align: "center" } }],
      ["IRAS letter intake from the mailbox, matched to the client by UEN", rate(1, "Custom build"), rate(1, "Custom build"), rate(0, "Not covered"), L(2, "Demonstrated")],
      ["AI first draft structured around the IRAS questions", rate(1, "Build on vendor AI"), rate(1, "Build in Copilot Studio"), rate(1, "Research aid, no reply flow"), L(2, "Demonstrated")],
      ["Multi-level approvals, send-back, optional department-head stage", rate(2, "Configure"), rate(1, "Build in Power Automate"), rate(0, "Not covered"), L(2, "Demonstrated")],
      ["Chinese walls by department, engagement and restricted client", rate(2, "Configure"), rate(1, "SharePoint permissions"), rate(0, "Not covered"), L(2, "Built in, configured")],
      ["Client approval on a private page, no login, every round kept", rate(1, "Portal licence + build"), rate(1, "Custom build"), rate(0, "Not covered"), L(2, "Demonstrated")],
      ["Append-only audit of every person and agent action", rate(2, "Built in"), rate(1, "Spread across products"), rate(1, "Within the product only"), L(2, "Demonstrated")],
      ["Private AI model on PwC hardware; no data leaves", rate(1, "Mostly cloud AI"), rate(0, "Azure cloud"), rate(0, "Vendor cloud"), L(2, "Built in, either model")],
      ["Rules, YA changes and roles changed by configuration", rate(2, "Admins + developers"), rate(1, "Low-code, many artefacts"), rate(1, "Vendor-controlled"), L(2, "Demonstrated")],
      ["Deadline watch, escalation and management dashboards", rate(2, "Configure"), rate(1, "Power BI build"), rate(1, "Due-date tracking"), L(2, "Built in, configured")],
      ["Leave cover, reassignment, forward and backward moves", rate(2, "Configure"), rate(1, "Custom build"), rate(0, "Not covered"), L(1, "Proposed, in discovery")],
      ["7 years of history migrated and searchable", rate(1, "Migration project"), rate(1, "Migration project"), rate(0, "Not covered"), L(2, "Migration Hub")],
      ["Singapore tax content (rates, guides, IRAS practice)", rate(0, "Not covered"), rate(0, "Not covered"), rate(2, "Core strength"), L(1, "PwC content; connect to C")],
      [{ text: "Requirements met as delivered", options: { bold: true, color: WHITE, fill: { color: INK } } },
        { text: "6 of 12", options: { bold: true, color: WHITE, fill: { color: INK }, align: "center" } },
        { text: "0 of 12", options: { bold: true, color: WHITE, fill: { color: INK }, align: "center" } },
        { text: "1 of 12", options: { bold: true, color: WHITE, fill: { color: INK }, align: "center" } },
        { text: "10 of 12", options: { bold: true, color: WHITE, fill: { color: BLUE }, align: "center" } }],
    ];
    table(s, rows, MX, 1.62, CW, [4.13, 2.0, 2.0, 2.0, 2.0], { fs: 10.5, rowH: 0.345 });
    s.addText([
      { text: "● ", options: { color: OK } }, { text: "Met by configuration     " },
      { text: "● ", options: { color: PART } }, { text: "Needs custom build, add-on licence or another product     " },
      { text: "● ", options: { color: NO } }, { text: "Not covered     " },
      { text: "Lira Unity entries use the evidence labels in this deck; the two amber items are settled in discovery.", options: { italic: true } },
    ], { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 9.5, color: GREY, margin: 0, isTextBox: true });
  }

  {
    const s = content("06  Market benchmark  ·  Value", "Beyond features: Lira Unity is the option that is easiest to work in, change and trust", "Value, not just cost");
    const D = (t) => ({ text: t, options: { color: INK, fill: { color: "E3ECFF" }, bold: true } });
    const rows = [
      ["Lens", "A  Workflow platform + build", "B  Microsoft stack + build", "C  Tax technology suite", { text: "D  Lira Unity", options: { fill: { color: BLUE } } }],
      ["Benefit to the work", "Generic case screens; tax teams work in a tool built for IT and service cases", "Familiar apps, but one letter is spread across Outlook, Teams, SharePoint and Power Apps", "Excellent research and filing; letters are still handled by email", D("One record per letter: agent summary, draft, team and timeline; clients approve on a private page")],
      ["Time to value", "Long build programme: design, build and test the flow, portal and AI", "Build programme across several products, then integration testing", "Quick to deploy, but does not deliver the workflow", D("Core flow already demonstrated; discovery then configuration, pilot and rollout")],
      ["Ease of change and upkeep", "Changes need certified developers; custom code is regression-tested on every upgrade", "Many flows and apps, each owned and maintained separately", "Roadmap set by the vendor", D("PwC administrators change rules, roles and letter types by configuration; every change is versioned")],
      ["Control and confidentiality", "Strong roles; AI mostly through the vendor’s cloud services", "AI in Microsoft’s cloud; walls depend on SharePoint permissions", "Client data in the vendor’s cloud", D("Private model on PwC hardware; walls enforced in the data, the workflow and the AI")],
      ["Cost that makes sense", "Platform licences, an AI uplift, a build team and a platform team", "Per-user licences plus AI credits that rise with use, plus a build", "Per-seat licences, and a workflow tool is still needed", D("One price; the same whichever AI model; no per-use AI charges in the PwC-hosted model")],
      ["Who stands behind it", "Vendor for the platform, an integrator for the build", "Microsoft for products, an integrator for the build", "Vendor, for its own scope only", D("Appinventiv, accountable end to end under one contract")],
    ];
    table(s, rows, MX, 1.62, CW, [2.05, 2.52, 2.52, 2.4, 2.64], { fs: 10.5, rowH: 0.7 });
    s.addText("Appinventiv assessment based on public product information. Established products remain valuable where they are strong: PwC keeps its tax suites for research and filing, and Lira Unity connects to them.",
      { x: MX, y: 6.55, w: CW, h: 0.32, fontSize: 9.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("06  Market benchmark  ·  Five-year cost", "Five-year cost of ownership: for the alternatives, the licence is only the start", "Platform cost");
    const D = (t) => ({ text: t, options: { color: INK, fill: { color: "E3ECFF" }, bold: true } });
    const rows = [
      ["Cost element (600 users, 5 years)", "A  Workflow platform + build", "B  Microsoft stack + build", "C  Tax technology suite", { text: "D  Lira Unity", options: { fill: { color: BLUE } } }],
      ["Platform licences", "Per user; enterprise quote required", "Power Apps / Copilot per user; e.g. Microsoft 365 Copilot about USD 30 per user per month", "Per seat; quote required", D("[  ] (section 07)")],
      ["AI usage", "Usage-based AI since 2026 (e.g. ServiceNow); 20–30% uplift reported", "Copilot Studio credits: USD 200 per 25,000 per month; grows with volume", "Add-on AI licences", D("No per-use charge in any option: same price for any model")],
      ["Building the IRAS flow, portal and AI drafting", "Large custom build", "Large custom build", "Not possible in the product", D("Configuration, included in implementation")],
      ["Integrations and 7-year migration", "Project cost", "Project cost", "Not covered", D("[  ] (section 07)")],
      ["Keeping it running each year", "Platform team; custom code retested on each upgrade", "Several product owners; upkeep of flows and apps", "Vendor-maintained", D("Annual support; PwC admins make changes")],
      ["Infrastructure", "Included in cloud subscription", "Included in cloud subscription", "Included in subscription", D("GPUs on PwC’s Azure (option 3) or included (options 1 and 2)")],
      [{ text: "Indicative five-year total", options: { bold: true, color: WHITE, fill: { color: INK } } },
        { text: "Licences + AI + build + team: quote required", options: { color: WHITE, fill: { color: INK } } },
        { text: "Licences + credits + build: quote required", options: { color: WHITE, fill: { color: INK } } },
        { text: "Does not meet the brief alone", options: { color: WHITE, fill: { color: INK } } },
        { text: "SGD [  ], fixed", options: { bold: true, color: WHITE, fill: { color: BLUE } } }],
    ];
    table(s, rows, MX, 1.62, CW, [2.45, 2.4, 2.5, 2.2, 2.58], { fs: 10.5, rowH: 0.56 });
    s.addText("Public list prices as of December 2026 (Microsoft, ServiceNow press coverage); other vendors do not publish enterprise prices. Figures are indicative and exclude PwC’s internal effort.",
      { x: MX, y: 6.42, w: CW, h: 0.45, fontSize: 9.5, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
    note("Five-year cost slide: Lira Unity totals to fill from section 07; consider adding indicative build estimates for options A and B.");
  }

  {
    const s = content("06  Market benchmark  ·  Return", "The value case: what PwC measures in the pilot to prove the return before rollout", "Value benefit");
    const rows = [
      ["Value driver", "How it is measured", "Today (baseline)", "With Lira Unity (target)"],
      ["Preparer and manager hours per letter", "Time from intake to signed reply, by role", "[  ] h", "[  ] h"],
      ["Letters handled per year", "IRAS letters across Corporate and International Tax", "[  ]", "[  ] with the same team"],
      ["Replies on time", "Share of replies sent before the IRAS due date", "[  ]%", "[  ]%"],
      ["Rework after review", "Send-backs per letter, preparer to engagement leader", "[  ]", "[  ]"],
      ["Client turnaround", "Days from draft sent to client approval", "[  ] days", "[  ] days"],
      ["Audit and review preparation", "Hours to assemble evidence for a quality review", "[  ] h", "Minutes: the record is the evidence"],
    ];
    table(s, rows, MX, 1.62, 8.1, [2.5, 2.9, 1.2, 1.5], { fs: 10.5, rowH: 0.52 });
    const px = 9.0, pw = W - MX - px;
    s.addShape(pres.shapes.RECTANGLE, { x: px, y: 1.62, w: pw, h: 4.7, fill: { color: INK }, line: { color: INK } });
    s.addText("How the return is worked out", { x: px + 0.25, y: 1.8, w: pw - 0.5, h: 0.35, fontSize: 14, bold: true, color: WHITE, margin: 0, isTextBox: true });
    const f = [
      ["Annual capacity released", "hours saved per letter × letters per year"],
      ["Annual value", "capacity released × blended hourly cost [  ]"],
      ["Plus", "fewer late replies and estimated assessments, and faster quality reviews"],
      ["Payback", "five-year cost of Lira Unity ÷ annual value"],
    ];
    f.forEach((r, i) => s.addText([{ text: r[0], options: { bold: true, color: SKY, breakLine: true } }, { text: r[1], options: { color: "DCE6FF" } }],
      { x: px + 0.25, y: 2.3 + i * 0.9, w: pw - 0.5, h: 0.8, fontSize: 12, margin: 0, valign: "top", isTextBox: true }));
    s.addText("No numbers are assumed: PwC’s baseline is measured in discovery and the targets are agreed as go/no-go criteria for the pilot.",
      { x: MX, y: 6.45, w: CW, h: 0.4, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("06  Market benchmark  ·  Conclusion", "Why Lira Unity is the best choice for PwC’s IRAS correspondence");
    const why = [
      ["LuListChecks", "Fits the whole requirement", "The only option that runs the full flow, from mailbox to client sign-off, without a custom build. The core flow is already demonstrated."],
      ["LuSmile", "Makes the work easier", "One record per letter, a first draft on arrival, deadlines watched for the team, and clients approve without email back-and-forth."],
      ["LuWrench", "Easy to change and maintain", "Each YA, PwC changes rules, roles and letter types by configuration. No custom code to rebuild or retest on upgrade."],
      ["LuShieldCheck", "Keeps PwC in control", "The AI runs on PwC’s hardware. Walls are enforced in the data and the AI, and every action is kept on record."],
      ["LuWallet", "A cost that makes sense", "One price, whichever AI model PwC chooses, with no per-use AI charges in the PwC-hosted model, and the return proven in the pilot."],
      ["LuHandshake", "One accountable partner", "Appinventiv delivers, supports and stands behind the whole solution under one contract."],
    ];
    for (let i = 0; i < why.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      await card(s, MX + c * 4.1, 1.72 + r * 2.2, 3.93, 2.02, { icon: why[i][0], iconInline: true, title: why[i][1], body: why[i][2], fs: 11.5, tfs: 13.5 });
    }
    s.addText([{ text: "Bottom line  ", options: { bold: true, color: WHITE } }, { text: "Established platforms can be made to do this job, at the cost of a build, ongoing usage charges and AI outside PwC. Lira Unity does it as configured, inside PwC, at a fixed price.", options: { color: "DCE6FF" } }],
      { shape: pres.shapes.RECTANGLE, x: MX, y: 6.15, w: CW, h: 0.6, fill: { color: BLUE }, line: { color: BLUE }, fontSize: 12, margin: 10, valign: "middle", isTextBox: true });
  }

  // ======================= 07 COMMERCIALS =======================
  section("07 Commercials");
  divider("07", "Commercial framework", "Three hosting options, each priced for three consecutive years, plus optional items and the change-request rate.");

  {
    const s = content("07  Commercials", "Each hosting option is priced for three consecutive years, on the same structure, so PwC can compare like with like", "PwC email: commercials");
    const rows = [
      ["Cost line", "What it covers", "Option 1: we host", "Option 2: we host, data in PwC", "Option 3: PwC hosts"],
      ["One-time set-up (year 1)", "Discovery, configuration of the IRAS process and agents, integrations, migration, training", "Included", "Included, plus private-link set-up", "Included, plus installation in PwC’s Azure"],
      ["Platform subscription (yearly)", "Lira Unity for 600 users in three environments; all new releases and standard connectors", "Included", "Included", "Included"],
      ["Hosting and AI infrastructure (yearly)", "Servers, GPUs and storage for the three environments", "In our fee", "Platform in our fee; data stores on PwC’s Azure bill", "On PwC’s Azure bill (sizing in section 04)"],
      ["Yearly maintenance and support", "Level 2 and 3 support, patches, upgrades, monitoring, agreed response times", "Included", "Included", "Included, installed in PwC’s windows"],
      ["Professional services for enhancements (yearly)", "A bank of hours for new workflows, agents and changes; unused hours roll over within the year", "Optional bank", "Optional bank", "Optional bank"],
      ["Change requests", "Work beyond the bank, at a fixed hourly rate", "Same rate", "Same rate", "Same rate"],
    ];
    table(s, rows, MX, 1.62, CW, [2.6, 3.98, 1.85, 1.85, 1.85], { fs: 10.5, rowH: 0.55 });
    s.addText("Our price does not change with the AI model PwC chooses (Lira LLM or an open-source model): the set-up effort is the same.", { x: MX, y: 5.75, w: CW, h: 0.35, fontSize: 11.5, bold: true, color: DEEP, margin: 0, isTextBox: true });
    s.addText("The next three slides give the three-year figures for each option. Optional items and the change-request rate follow them.", { x: MX, y: 6.15, w: CW, h: 0.35, fontSize: 11, color: GREY, margin: 0, isTextBox: true });
  }

  const B = "[  ]";
  const yearTable = (s, extraOne, hosting) => {
    const bold = (t) => ({ text: t, options: { bold: true, color: INK } });
    const rows = [
      ["#", "Component", "Basis", "Year 1", "Year 2", "Year 3", "3-year total"],
      ["1", "Discovery: configuration design, sign-off of proposed items", "Fixed fee", B, "—", "—", B],
      ["2", "Implementation: IRAS process, agents, rules, roles, in 3 environments", "Fixed fee", B, "—", "—", B],
      ["3", "Integrations: IRAS mailbox, SharePoint, staff SQL database, Entra ID SSO", "Fixed fee", B, "—", "—", B],
      ["4", "Data migration (7 years of compliance records)", "Fixed fee", B, "—", "—", B],
      ["5", extraOne, "Fixed fee", B, "—", "—", B],
      ["6", "Training and handover", "Fixed fee", B, "—", "—", B],
      ["", bold("One-time subtotal"), "", bold(B), "—", "—", bold(B)],
      ["7", "Platform subscription: dev, staging and production", "Per year", B, B, B, B],
      ["8", hosting[0], hosting[1], hosting[2], hosting[2], hosting[2], hosting[2]],
      ["9", "Yearly maintenance and support", "Per year", B, B, B, B],
      ["10", "Professional services bank for enhancements: [  ] hours a year", "Per year", B, B, B, B],
      ["", bold("Recurring subtotal"), "", bold(B), bold(B), bold(B), bold(B)],
      ["", bold("Total"), "", bold(B), bold(B), bold(B), bold(B)],
    ];
    table(s, rows, MX, 1.62, CW, [0.45, 5.0, 1.55, 1.25, 1.25, 1.25, 1.38], { fs: 10.5, rowH: 0.31 });
    s.addText([{ text: "Change requests beyond the bank: ", options: { bold: true, color: INK } }, { text: "SGD [  ] per hour, or SGD [  ] per day. Prices in SGD, excluding GST.", options: { color: GREY } }],
      { x: MX, y: 6.15, w: CW, h: 0.3, fontSize: 11, margin: 0, isTextBox: true });
  };
  {
    const s = content("07  Commercials  ·  Option 1", "Option 1, Appinventiv hosts (platform as a service): three-year cost", "Cost of option 1 over 3 years");
    yearTable(s, "Dedicated PwC environment in Singapore: set-up and private connection", ["Hosting and AI infrastructure, 3 environments", "Per year", B]);
  }
  {
    const s = content("07  Commercials  ·  Option 2", "Option 2, Appinventiv hosts with PwC’s data in PwC’s Azure: three-year cost", "Cost of option 2 over 3 years");
    yearTable(s, "Private Link and PwC-side data stores: set-up and hardening", ["Hosting of the platform and AI model, 3 environments", "Per year", B]);
    s.addText("PwC also pays its own Azure bill for the data stores in its tenant (database, documents, logs).", { x: MX, y: 6.45, w: CW, h: 0.3, fontSize: 10.5, italic: true, color: GREY, margin: 0, isTextBox: true });
  }
  {
    const s = content("07  Commercials  ·  Option 3", "Option 3, PwC hosts in its own Azure: three-year cost", "Cost of option 3 over 3 years");
    yearTable(s, "Installation and hardening in PwC’s Azure, 3 environments", ["Hosting and infrastructure: PwC’s Azure, sized in section 04", "PwC-borne", "PwC"]);
  }

  {
    const s = content("07  Commercials  ·  Optional items", "Optional items PwC can add to any option, priced separately", "Optional items");
    const rows = [
      ["Item", "What PwC gets", "Effort", "Price (SGD)"],
      ["Mobile app", "A thin mobile app on Lira’s APIs for partners on the move: tray, case view, approve or send back, notifications. Same security and SSO; can be distributed through PwC’s device management", "About 10 to 15 working days, during configuration", "[  ]"],
      ["Additional agents", "A new agent configured in Agent Studio for another letter type or task (for example NOA objections, stamp duty, GST), tested in the sandbox and approved", "Per agent", "[  ] per agent"],
      ["Custom agents", "An agent that needs new tools, a new connector or custom logic beyond configuration", "Scoped per request", "From the hours bank or at the change-request rate"],
      ["PwC presentation layer", "A PwC-branded front end over Lira’s APIs (beyond theme and logo), for example for PwC’s own clients", "Scoped per request", "[  ]"],
      ["Disaster-recovery standby", "Second copy of production (Azure East Asia or PwC’s data centre), with quarterly failover tests", "Per year", "[  ]"],
      ["Additional environment", "For example a separate training or performance-test environment", "Per year", "[  ]"],
    ];
    table(s, rows, MX, 1.62, CW, [2.3, 6.13, 2.2, 1.5], { fs: 10.5, rowH: 0.62 });
    s.addText("Branding (PwC logo, colours and theme) is included: company admins change it themselves.", { x: MX, y: 6.2, w: CW, h: 0.3, fontSize: 11, color: GREY, margin: 0, isTextBox: true });
    note("Mobile app effort (10–15 days) is what was said on the call; confirm scope (tray, case view, approve, notifications) and price. Optional item prices and the CR rate are blank for the commercial team.");
  }

  {
    const s = content("07  Commercials", "Inclusions and exclusions (all options unless stated)");
    const inc = [
      "Discovery phase ([  ] weeks): workshops, configuration specification, resolution of every proposed item",
      "Lira Unity platform for 600 named PwC users; unlimited client contacts for approvals",
      "IRAS letter response workflow, configured for PwC roles, approvals and SLAs",
      "Agents: letter intake, response drafting, filing and deadline watch",
      "RBAC set-up: departments, access roles, staff roles, Chinese-wall configuration",
      "Three environments: development, staging and production",
      "Integrations: central IRAS mailbox, SharePoint, staff SQL database, Entra ID SSO",
      "Client approval by email, private page or Teams; PwC-branded notifications",
      "Migration of 7 years of compliance data (~4,000 active records)",
      "UAT support, train-the-trainer, admin training and documentation",
      "Hypercare for [  ] weeks after go-live",
      "Configuration handover so PwC can make annual changes without us",
    ];
    const exc = [
      "Advisory data migration and advisory workflows",
      "PwC’s Azure infrastructure and GPUs (option 3) and PwC-side data stores (option 2)",
      "Direct electronic filing to IRAS (submission stays manual on myTax Portal)",
      "E-signature licences (DocuSign, Adobe Sign); Singpass onboarding",
      "Integrations beyond those listed; custom connectors; the optional items",
      "Data cleansing beyond agreed rules; manual data entry",
      "Tax content: rates, rules and positions stay PwC’s responsibility",
      "Changes to PwC systems needed for integration",
      "Penetration testing by a third party chosen by PwC",
      "New workflows beyond IRAS correspondence (change requests)",
      "Proposed items that discovery confirms as a build (priced before build starts)",
    ];
    const col = (x, t, items, color, ic) => {
      s.addText(t, { x: x + 0.5, y: 1.72, w: 5, h: 0.4, fontSize: 16, bold: true, color: INK, margin: 0, valign: "middle", isTextBox: true });
      s.addShape(pres.shapes.OVAL, { x, y: 1.74, w: 0.36, h: 0.36, fill: { color }, line: { color } });
      s.addText(items.map((it, j) => ({ text: it, options: { bullet: { indent: 14 }, breakLine: j < items.length - 1, paraSpaceAfter: 5 } })),
        { x, y: 2.3, w: 5.9, h: 4.3, fontSize: 12, color: INK, margin: 0, valign: "top", isTextBox: true });
    };
    col(MX, "Included", inc, GREEN);
    col(MX + 6.23, "Excluded", exc, RED);
    s.addImage({ data: await icon("LuCheck", HEX.white), x: MX + 0.07, y: 1.81, w: 0.22, h: 0.22 });
    s.addImage({ data: await icon("LuX", HEX.white), x: MX + 6.3, y: 1.81, w: 0.22, h: 0.22 });
    note("Inclusions/exclusions list is a draft for your edit (e.g. Completeness Check agent, OTP, hypercare duration).");
  }

  {
    const s = content("07  Commercials", "Commercial assumptions and dependencies");
    const items = [
      ["LuUsers", "Users and access", "600 named internal users; client contacts are not licensed users. PwC provides SSO (e.g. Entra ID) and user lists."],
      ["LuCalendarClock", "Timeline", "Prices assume a [  ]-week programme, starting [  ], with PwC SMEs available [  ] days per week."],
      ["LuDatabase", "Data", "PwC provides source extracts in agreed formats. Data quality issues beyond agreed rules are change requests."],
      ["LuPlug", "Integrations", "PwC grants access to the mailbox, DMS and test environments. Third-party API costs are PwC’s."],
      ["LuShieldCheck", "Security reviews", "One round of PwC security review and VAPT findings is included. Further rounds are charged at time and materials."],
      ["LuWallet", "Taxes and validity", "Prices exclude GST. Quote valid for [  ] days. Currency SGD."],
    ];
    for (let i = 0; i < items.length; i++) {
      const c = i % 2, r = Math.floor(i / 2);
      await card(s, MX + c * 6.18, 1.72 + r * 1.6, 5.95, 1.45, { icon: items[i][0], iconInline: true, title: items[i][1], body: items[i][2], fs: 12 });
    }
  }

  // ======================= 08 YOUR QUESTIONS =======================
  section("08 Your questions answered");
  divider("08", "Your questions answered", "Every question from our last session and from your email, with the answer and where it is shown in this document.");
  const qaLv = (k) => ({ text: LEVELS[k].long, options: { bold: true, color: k === "X" ? "B98900" : (k === "P" ? BLUE : GREEN), fontSize: 9.5 } });
  const qa = (kick, title, rows, fs = 11) => {
    const s = content("08  Questions  ·  " + kick, title);
    table(s, [["Your question", "Our answer", "Status"], ...rows.map((r) => [r[0], r[1], qaLv(r[2])])], MX, 1.55, CW, [3.3, 7.38, 1.45], { fs, boldFirst: true, rowH: 0.66 });
    s.addText("Status: Demonstrated = shown in the recorded demos  ·  Platform capability = part of Lira Unity, configured in discovery  ·  Proposed approach = our design, confirmed in discovery", { x: MX, y: 6.62, w: CW, h: 0.25, fontSize: 9, color: HEX.mute, margin: 0, isTextBox: true });
    return s;
  };

  {
    const s = content("08  Questions  ·  Your email", "Your email questions, and where this document answers them");
    const rows = [
      ["Your request", "Answer in brief", "Where"],
      ["1. Architecture where Appinventiv hosts (PaaS), with where processing happens and where data resides", "Dedicated single-tenant environment on Azure in Singapore. Processing and data are both there.", "Section 04, option 1"],
      ["2. Architecture where Appinventiv hosts but data stays in PwC’s environment", "Platform and model run in our environment; PwC’s data stays in PwC’s Azure tenant, reached over Private Link and processed in memory.", "Section 04, option 2"],
      ["3. Architecture where PwC hosts, with recommended infrastructure", "Everything in PwC’s Azure subscription, with the Azure services and GPU sizes for each environment.", "Section 04, option 3 and infrastructure"],
      ["Cost of each option for 3 years: subscription, maintenance, professional services, change-request rate", "One three-year table per option, on the same structure.", "Section 07"],
      ["Optional items: mobile app, added or customised agents", "Priced separately, for any option.", "Section 07, optional items"],
      ["Three environments: development, staging, production", "Included in every option and in every price.", "Section 04, environments; section 07"],
    ];
    table(s, rows, MX, 1.62, CW, [4.6, 5.33, 2.2], { fs: 11, rowH: 0.62 });
  }

  qa("Configuration", "Setting up and changing workflows", [
    ["If we have 100 workflows, do we configure each one in Lira?", "No. A department’s usual route (who reviews, who signs, how clients approve) is set once and reused. New letter types reuse it and only add what is different, such as a template or an agent. Common processes also start from the process gallery.", "P"],
    ["How easy is it to configure? There are many tabs.", "Most work starts with a plain-English description: Lira asks its questions and proposes the flow (shown in the new demo). The tabs are for fine detail. Our team sets the baseline in the first weeks, then PwC’s own staff, even junior ones, make changes through the same approval steps.", "D"],
    ["What is the first step: upload all our letters for the AI to study?", "Describe the process and give Lira samples: letter types, your response templates and any workflow documents. Lira shows what it understood; once approved, it becomes the process. A process starts on a real letter only when it arrives in the IRAS mailbox.", "D"],
    ["Can a template tell the agent which letter type it is (CITQ, NOA, stamp duty)?", "Yes. Each letter type has samples and rules; the intake agent classifies each letter. A letter whose type isn’t configured is marked Other and waits for Tax Operations (shown in the new demo).", "D"],
    ["Who looks after configuration after go-live?", "Three choices: we train PwC’s team, a dedicated Appinventiv specialist, or a PwC hire we train. Changes stay behind maker-checker approval either way.", "P"],
  ]);

  qa("Letter intake", "How letters are picked up and matched", [
    ["How does the agent know a new mail has arrived: push or pull?", "Either. The agent can listen in real time or poll on a schedule, for example every 5 seconds in office hours and every 5 minutes or hourly outside them. The schedule is set on the agent (shown in Agent Studio).", "P"],
    ["If 10 of 20 mails were read, does the next run start from the 11th?", "Yes. Each mail is marked as processed, so it is never picked up twice.", "P"],
    ["Can we re-read a whole month for reconciliation?", "Yes. A reconciliation run re-reads a date range (for example the 1st to the last day of the month) and reports anything missed, without creating duplicates.", "P"],
    ["What if the client in the letter isn’t in our system?", "The letter is not processed automatically; it waits for Tax Operations. If PwC wants, a further agent can propose a new client record for approval.", "D"],
    ["How does it find the client name in the letter?", "Lira reads the PDF in order, top to bottom, header and footer included, so it keeps the context of each field (for example the UEN next to the company name) instead of loose OCR text. The UEN is the matching key.", "P"],
    ["Are irrelevant mails ignored?", "Yes. Only mails that match the letter types a process covers enter it; the rest are left alone.", "D"],
  ]);

  qa("People and data", "Staff data, connectors and the user’s own tasks", [
    ["Our staff database is in SQL. Do we enter joiners and leavers by hand?", "No. Lira connects to the SQL database (or Entra ID through SSO) and keeps people, designations and departments in step. Anyone can still be moved between departments with a click.", "P"],
    ["Is a connection one table? Can it read views and stored procedures?", "One connection is one database. PwC chooses which tables or views Lira may use, or gives a SQL query, so access can be limited to exactly what a workflow needs. Lira shows the tables it found for PwC to confirm before data flows.", "P"],
    ["How many connectors are there?", "About 200 ready-made connectors (Microsoft 365, SharePoint, SQL Server, Oracle, SAP and more). An admin sets up each connection once; builders only see connections that exist. New connectors arrive with the subscription.", "P"],
    ["As a preparer, where do I see my work?", "In the Outstanding Tray: everything waiting on the user or their group, with reminders. Tasks from Slack or Teams can appear there too once connected.", "D"],
  ]);

  qa("Look, feel and mobile", "Branding, presentation and mobile access", [
    ["Can we change the look and feel?", "Yes. Company admins change logo, colours and theme themselves. Dashboards and screens can be arranged per department.", "P"],
    ["Can we have our own front end?", "Yes. Lira exposes its full API, so Appinventiv can build a PwC presentation layer once, with as many templates as needed, while the data, intelligence and workflow stay in Lira.", "P"],
    ["Our partners travel. Does it run on mobile?", "Yes, as an optional thin mobile app on Lira’s APIs: tray, case view, approve or send back, notifications. About 10 to 15 working days to build during configuration. Priced as an optional item.", "X"],
  ], 11.5);

  qa("Environments", "Development, staging and production", [
    ["We have development, UAT and production. How do changes move to production?", "As a signed, versioned package of configuration (workflows, agents, templates, rules), promoted only after testing and a named approval. No code is deployed.", "X"],
    ["Is one environment cheaper than three?", "One is cheaper, but three don’t cost three times as much: Development and staging are much smaller than production. Your email asks for three, and every option is priced that way.", "P"],
    ["Do testers and developers need licences like production users?", "No. Non-production environments are priced as their own lines, not per person.", "P"],
    ["What stops an accidental deployment?", "Maker-checker: a release needs approval by a named person, after the sandbox scenarios pass (shown in the new demo).", "D"],
  ], 11.5);

  qa("AI learning and control", "If the AI is taught something wrong", [
    ["If we teach the AI something wrong, can we go back?", "Yes. Lira doesn’t retrain the model on PwC’s data: what it “learns” is configuration (playbooks, prompts, templates, rules, knowledge sources), and every change is a version. Rolling back to the earlier version restores exactly what it did before.", "D"],
    ["Does the AI model keep what we feed it?", "No. Information stays in the application layer; the model does not store or learn from PwC data. Knowledge documents can be removed or replaced at any time.", "P"],
    ["How do we stop a junior’s mistake reaching production?", "Maker-checker: one person changes, another approves, after tests in the sandbox. Guardrails also apply at all times: tone, no abusive or rude language, permitted actions only.", "D"],
    ["Can personal information be hidden from some people?", "Yes. A workflow can mask personal data so internal reviewers see a processed letter without the personal details; each role sees only what its access allows.", "P"],
  ], 11.5);

  qa("Architecture and hosting", "Where Lira runs, who maintains it and how it stays available", [
    ["Is Lira a platform as a service?", "It can be: Appinventiv-hosted (PaaS), Appinventiv-hosted with data in PwC’s Azure, or hosted by PwC. All three are in section 04.", "P"],
    ["If you host and our data is in our Azure, where does processing happen?", "In Appinventiv’s dedicated environment in Singapore, in memory. PwC’s data stays in its tenant and is reached over Private Link (option 2).", "X"],
    ["If we host, who maintains it, and do we get new features?", "Appinventiv supports it under the yearly maintenance; every release and connector is included, and PwC chooses when to install it.", "X"],
    ["What about HA and BCP? Does a standby need another licence?", "Production spans three availability zones in Singapore; DR is PwC’s choice of standby site. No second per-user licence; standby is its own line.", "P"],
    ["Can you integrate more external solutions as we scale?", "Yes. Lira is built on microservices that scale horizontally and vertically; new integrations are configuration, and a rare connector can be built and published for PwC.", "P"],
  ], 11.5);

  // ======================= 09 NEXT STEPS =======================
  section("09 Next steps");
  {
    const s = content("09  Next steps", "Next steps: a decision from PwC, then discovery starts. No further demo sessions are needed");
    const steps = [
      ["Now", "Review this proposal", "The new demo is in section 03, the three hosting options in section 04, three-year costs in section 07 and your questions in section 08."],
      ["Decision", "Choose the option", "Hosting option 1, 2 or 3, optional items (mobile app, extra agents) and the pilot department."],
      ["Contract", "Sign discovery and build", "Statement of work for discovery, with build, migration and rollout priced as options to confirm at its end."],
      ["Discovery: [ ] weeks", "Configure and confirm", "Everything labelled platform capability or proposed approach is configured or resolved, then build and pilot begin."],
    ];
    for (let i = 0; i < steps.length; i++) {
      const x = MX + i * 3.08, dark = i === 3;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.85, w: 2.9, h: 3.6, fill: { color: dark ? BLUE : TINT }, line: { color: dark ? BLUE : TINT } });
      s.addText(steps[i][0], { x: x + 0.25, y: 2.05, w: 2.4, h: 0.35, fontSize: 12, bold: true, color: dark ? "DCE6FF" : BLUE, margin: 0, isTextBox: true });
      s.addText(steps[i][1], { x: x + 0.25, y: 2.45, w: 2.4, h: 0.8, fontFace: "Arial", fontSize: 18, bold: true, color: dark ? WHITE : INK, margin: 0, valign: "top", isTextBox: true });
      s.addText(steps[i][2], { x: x + 0.25, y: 3.3, w: 2.45, h: 2.0, fontSize: 12.5, color: dark ? WHITE : GREY, margin: 0, valign: "top", isTextBox: true });
      if (i < 3) s.addImage({ data: await icon("LuChevronRight", HEX.blue), x: x + 2.92, y: 3.5, w: 0.15, h: 0.3 });
    }
    s.addText([{ text: "Decisions needed from PwC: ", options: { bold: true, color: INK } }, { text: "hosting option, optional items, pilot department, disaster-recovery choice, and owners for the discovery workshops. We will send the security clearance pack for the chosen option.", options: { color: GREY } }],
      { x: MX, y: 5.8, w: CW, h: 0.6, fontSize: 13, margin: 0, valign: "middle", isTextBox: true });
  }

  // closing
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: curSection });
    s.addImage({ path: LOGO_WHITE, x: MX, y: 0.55, w: 0.36 * LOGO_R, h: 0.36 });
    s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 8.3, y: 0.9, w: 4.6, h: 5.7, fill: { color: HEX.ink }, line: { color: BLUE, width: 3 } });
    s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 9.45, y: 2.65, w: 2.3, h: 2.85, fill: { color: BLUE, transparency: 78 }, line: { color: SKY, width: 1 } });
    s.addText("Agents prepare. People decide. Clients approve.", { x: MX, y: 2.6, w: 7.5, h: 1.6, fontFace: "Arial", fontSize: 36, bold: true, color: WHITE, margin: 0, valign: "top", isTextBox: true });
    s.addText("Thank you", { x: MX, y: 4.4, w: 7, h: 0.5, fontSize: 20, color: BLUE, bold: true, margin: 0, isTextBox: true });
    s.addText("[Contact name, title, email]", { x: MX, y: 5.0, w: 7, h: 0.4, fontSize: 13, color: "BFC6D4", margin: 0, isTextBox: true });
  }

  // ======================= APPENDIX (internal build only) =======================
  if (INTERNAL) {
    section("Appendix");
    {
      const s = content("Appendix  ·  Internal only, not for PwC", "What else PwC will want from us, beyond the questions they asked");
      const rows = [
        ["Area", "What PwC is likely to ask or need", "Why we think so"],
        ["Security clearance pack", "Architecture and data-flow per option, data residency statement, controls matrix, pen-test summary, DPA, subprocessors, PIM/support-access procedure", "Their IT lead said nothing starts without security clearance"],
        ["Certifications", "SOC 2 / ISO 27001 status: certified, or controls mapped only. Hosting provider certificates", "Standard vendor due diligence; our document only maps controls"],
        ["Scoring", "Like-for-like answers vendor by vendor: they will ask every vendor the same questions", "They said this is their scoring metric"],
        ["Azure fit", "Entra ID SSO, Private Link, PwC keys (CMK), Defender, Sentinel, Intune for mobile; GPU quota in Southeast Asia", "PwC runs on Azure and wants data in its own tenant"],
        ["Cost of environments", "Delta between one environment and three; infra cost of option 3 on their Azure bill", "They asked whether one environment is cheaper; UAT is sized smaller"],
        ["Licensing basis", "What exactly is licensed (users, environments, standby), and what happens as users grow beyond 600", "Questions on UAT licences and HA licences"],
        ["Upgrades when self-hosted", "Release calendar, support window (N/N-1), breaking-change policy, who installs and under whose change control", "Question on 1 January vs 4 April features"],
        ["AI behaviour", "Model card, accuracy measurement, no training on their data, prompt and output logging, retention, PII masking", "Questions on teaching the AI wrong things and unlearning"],
        ["Exit", "Data export format, configuration export, escrow for option 3, deletion certificate", "Ownership questions on option 3 (\u201cI take your Lira\u201d)"],
        ["SLAs", "Response and resolution times per priority, availability commitment, service credits", "They asked for maintenance and support in commercials"],
        ["Mobile app", "Platforms, MDM/Intune, offline behaviour, push notifications, security review", "Partners on the move; listed as optional"],
        ["Second video", "The user said two new videos; only one arrived in this session", "Add the second demo if it covers other changes"],
      ];
      table(s, rows, MX, 1.5, CW, [2.0, 6.33, 3.8], { fs: 9.5, rowH: 0.36 });
    }
    const tag = (k) => k ? { text: LEVELS[k].long, options: { color: k === "X" ? "B98900" : (k === "P" ? BLUE : GREEN), bold: true } } : { text: "Note", options: { color: RED, bold: true } };
    const rows = REVIEW.map((r) => [String(r.slide), tag(r.k), r.note]);
    const per = 17;
    for (let p0 = 0; p0 < rows.length; p0 += per) {
      const s = content("Appendix  ·  Internal only, not for PwC", "Discovery register (" + (p0 / per + 1) + " of " + Math.ceil(rows.length / per) + "): items to configure, confirm or edit");
      table(s, [["Slide", "Level", "Item"], ...rows.slice(p0, p0 + per)], MX, 1.55, CW, [0.7, 1.7, 9.73], { fs: 9, boldFirst: true, rowH: 0.28 });
    }
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT, "slides:", pres.slides.length, "review items:", REVIEW.length);
}
build().catch((e) => { console.error(e); process.exit(1); });
