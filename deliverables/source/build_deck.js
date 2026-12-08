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
  P: { t: "PLATFORM CAPABILITY", fill: HEX.blue, color: HEX.white, long: "Platform capability", desc: "Part of Lira Unity (visible in the demo or stated by AIVeda); configured for PwC in discovery" },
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
      { text: "Functional solution and commercial framework", options: { bold: true, color: WHITE, breakLine: true } },
      { text: "December 2026  ·  Draft for discussion", options: { color: "8A93A6" } },
    ], { x: MX, y: 5.85, w: 7, h: 0.7, fontSize: 12, margin: 0, isTextBox: true });
  }

  // ---------------- AGENDA ----------------
  {
    const s = content("Contents", "What this document covers");
    const items = [
      ["", "Executive summary", "The proposal on one page, and what it means for PwC"],
      ["01", "Context and problem statement", "Why tax correspondence needs a co-pilot, not another tool"],
      ["02", "Solution overview", "Lira Unity, the co-pilot model, the end-to-end flow and data flow"],
      ["03", "Functional solution", "Roles, workflow, approvals, agents, guardrails, client sign-off, chat, connectors and migration"],
      ["04", "Technical solution", "Architecture, security, integration, hosting and sizing (to follow)"],
      ["05", "Delivery approach", "Discovery, implementation plan, RACI, support model and risks"],
      ["06", "Commercial framework", "Two models, PwC-hosted and SaaS, with inclusions and exclusions"],
      ["07", "Next steps", "Decision and mobilisation"],
    ];
    items.forEach((it, i) => {
      const y = 1.62 + i * 0.63;
      s.addText(it[0] || "—", { x: MX, y, w: 0.9, h: 0.52, fontFace: "Arial", fontSize: 22, bold: true, color: BLUE, margin: 0, valign: "middle", isTextBox: true });
      s.addText([{ text: it[1], options: { bold: true, fontSize: 15, color: INK, breakLine: true } }, { text: it[2], options: { fontSize: 11.5, color: GREY } }],
        { x: MX + 1.0, y, w: 7.2, h: 0.54, margin: 0, valign: "middle", isTextBox: true });
      s.addShape(pres.shapes.LINE, { x: MX, y: y + 0.58, w: 8.2, h: 0, line: { color: HEX.line, width: 0.75 } });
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
      ["What we propose", "LuWorkflow", "Lira Unity, an agentic workflow platform, configured for PwC: agents read and match each letter, draft a first reply and chase deadlines. PwC’s hierarchy reviews and signs off, and the client approves on a private page."],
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
      ["2", "recorded demos of the core flow: client approves; client asks for a change"],
      ["5", "workflow stages, from mailbox to IRAS submission, configured without code"],
      ["600", "PwC users in scope, with 7 years of compliance history to migrate"],
      ["2", "commercial models: PwC-hosted or SaaS"],
    ];
    facts.forEach((f, i) => {
      const y = 2.32 + i * 0.82;
      s.addText(f[0], { x: 8.85, y, w: 1.0, h: 0.62, fontFace: "Arial", fontSize: 26, bold: true, color: SKY, margin: 0, valign: "middle", isTextBox: true });
      s.addText(f[1], { x: 9.85, y, w: 2.7, h: 0.62, fontSize: 11, color: "DCE6FF", margin: 0, valign: "middle", isTextBox: true });
    });
    s.addText([{ text: "The ask  ", options: { bold: true, color: WHITE } }, { text: "Choose a hosting model and start a paid discovery phase, in which every item labelled platform capability or proposed approach is configured or confirmed.", options: { color: "DCE6FF" } }],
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
  divider("02", "Solution overview", "Lira Unity is AIVeda’s agentic workflow platform: workflows, agents, rules and connectors are configured, not coded.");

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

  // Demo videos
  {
    const s = content("03  Functional solution  ·  Demo", "Two recorded scenarios show the full flow, the positive path and a client-requested change", "Positive and negative scenarios", "D");
    const vids = [
      { file: "demo1_client_approves.mp4", poster: "poster1.jpg", t: "Scenario A: client approves first time", d: "Harbourline Logistics. Firm set-up, client onboarding, workflow and agent configuration, then one IRAS letter from mailbox to client approval and submission.", dur: "5 min 24 s" },
      { file: "demo2_client_requests_change.mp4", poster: "poster2.jpg", t: "Scenario B: client asks for a change", d: "Kranji Cold Chain. The client spots incorrect figures and sends the reply back. The team corrects it, the engagement leader signs again and the client approves version 2.", dur: "4 min 37 s" },
    ];
    for (let i = 0; i < 2; i++) {
      const v = vids[i], x = MX + i * 6.2, w = 5.93, vh = w * 9 / 16 * 0.95;
      const cover = "image/jpeg;base64," + fs.readFileSync(path.join(S, "media", v.poster)).toString("base64");
      s.addMedia({ type: "video", path: path.join(S, "media", v.file), x, y: 1.75, w, h: vh, cover });
      s.addText([{ text: v.t, options: { bold: true, fontSize: 15, color: INK, breakLine: true } }, { text: v.d, options: { fontSize: 12, color: GREY } }],
        { x, y: 1.85 + vh, w, h: 1.05, margin: 0, valign: "top", isTextBox: true });
      s.addText([{ text: "▶  Watch online: ", options: { bold: true, color: BLUE } }, { text: "[link to be added]", options: { color: GREY } }, { text: "   ·   " + v.dur, options: { color: HEX.mute } }],
        { x, y: 2.95 + vh, w: 4.6, h: 0.3, fontSize: 11, margin: 0, isTextBox: true });
      if (i === 0) note("Demo video links: videos are embedded in the deck (play in slideshow). Add hosted links (SharePoint, YouTube unlisted or Vimeo) for readers outside PowerPoint.");
    }
    s.addText("Both videos play inside this deck in slideshow mode. Screenshots on the following slides come from these recordings. The demo uses a fictional firm (Taxpost Advisory) and specimen IRAS letters.", { x: MX, y: 6.6, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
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
      ["LuHistory", "6  Traceable and reviewable", "Every agent run, prompt version and output is logged. Quality and Risk can sample-review AI drafts against the final replies.", ["P", "Prompt/model version logging per run and QA sampling (AIVeda governance page lists prompt and response monitoring and model version control)."]],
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
      ["LuBrainCircuit", "Access-aware AI", "Search, chat and agents retrieve only documents the requester is entitled to see. Retrieval is logged with permission provenance.", ["P", "Access-aware retrieval is listed on AIVeda’s governance page; confirm it applies to Lira Unity chat and agents."]],
      ["LuServer", "Private model", "The Lira LLM runs privately (on-prem, VPC or hybrid). Client data is not used to train shared models.", ["P", "Deployment region and no-training commitment to be confirmed in the technical section."]],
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

  // ======================= 04 TECHNICAL (placeholder) =======================
  section("04 Technical solution");
  divider("04", "Technical solution", "To follow: content will be added once the technical inputs are received from the platform team.");
  {
    const s = content("04  Technical solution", "Technical section: scope of content to be added");
    const topics = [
      ["LuLayers", "High-level architecture", "Components, services (microservices or modular monolith), data stores, scaling"],
      ["LuShieldCheck", "Security and compliance", "Standards and certifications, encryption, key management, SSO/MFA, VAPT, PDPA and MAS alignment"],
      ["LuBrainCircuit", "Lira LLM and AI guardrails", "Model, hosting region, private deployment, evaluation, prompt and response monitoring"],
      ["LuNetwork", "Agent orchestration", "How agents call each other, tool permissions, guardrails, failure handling"],
      ["LuPlug", "Integration architecture", "Connectors, APIs, databases, MCP, upstream and downstream data flows"],
      ["LuCloud", "Hosting and operations", "PwC-hosted and SaaS topologies, environments, DR/BCP, monitoring, SLAs"],
    ];
    for (let i = 0; i < topics.length; i++) {
      const c = i % 3, r = Math.floor(i / 3);
      await card(s, MX + c * 4.1, 1.75 + r * 2.35, 3.93, 2.15, { icon: topics[i][0], title: topics[i][1], body: topics[i][2], fs: 12 });
    }
    s.addText("PLACEHOLDER: this section will be completed when the technical information is received.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 11, bold: true, color: RED, margin: 0, isTextBox: true });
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
    s.addText("Discovery is a priced line item in both commercial models (section 06).", { x: MX, y: 6.25, w: 7.4, h: 0.3, fontSize: 11, italic: true, color: DEEP, margin: 0, isTextBox: true });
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
      ["Activity", "PwC Tax", "PwC Risk", "PwC IT and Security", "Appinventiv", "AIVeda"],
      ["Programme management and reporting", I, I, I, "A / R", Cc],
      ["Discovery workshops and configuration spec", "A", Cc, Cc, "R", Cc],
      ["Workflow, rules, roles and agent configuration", Cc, Cc, I, "A / R", Cc],
      ["Tax content: reply templates, YA parameters, positions", "A / R", Cc, I, Cc, I],
      ["Integrations: mailbox, DMS, SSO, Teams", I, I, "A", "R", Cc],
      ["Hosting and infrastructure (Model A)", I, I, "A / R", Cc, Cc],
      ["Hosting and infrastructure (Model B)", I, I, Cc, "A", "R"],
      ["Platform and Lira LLM: releases and fixes", I, I, I, Cc, "A / R"],
      ["Data migration: extracts and reconciliation sign-off", "A", Cc, "R", "R", Cc],
      ["Security review and VAPT", I, Cc, "A", "R", "R"],
      ["UAT and pilot", "A / R", Cc, Cc, "R", I],
      ["Training and change management", "A", I, I, "R", I],
    ];
    table(s, rows, MX, 1.72, CW, [4.3, 1.3, 1.3, 1.75, 1.75, 1.73], { fs: 10.5, center: true, rowH: 0.36 });
    s.addText("R  responsible     A  accountable     C  consulted     I  informed", { x: MX, y: 6.5, w: 8, h: 0.3, fontSize: 10.5, color: GREY, margin: 0, isTextBox: true });
    note("RACI is a draft: confirm split of responsibilities between Appinventiv and AIVeda, and PwC owner groups.");
  }

  {
    const s = content("05  Delivery  ·  Partners", "One accountable partner for PwC: Appinventiv leads delivery, AIVeda provides the platform");
    const col = (x, fill, tc, title, sub, items) => {
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.72, w: 5.95, h: 4.5, fill: { color: fill }, line: { color: fill } });
      s.addText([{ text: title, options: { bold: true, fontSize: 20, color: tc, breakLine: true } }, { text: sub, options: { fontSize: 12, color: tc === WHITE ? "DCE6FF" : BLUE, bold: true } }],
        { x: x + 0.3, y: 1.9, w: 5.4, h: 0.85, margin: 0, valign: "top", isTextBox: true });
      s.addText(items.map((t, j) => ({ text: t, options: { bullet: { indent: 14 }, breakLine: j < items.length - 1, paraSpaceAfter: 6 } })),
        { x: x + 0.3, y: 2.9, w: 5.4, h: 3.2, fontSize: 12.5, color: tc === WHITE ? WHITE : INK, margin: 0, valign: "top", isTextBox: true });
    };
    col(MX, INK, WHITE, "Appinventiv", "Delivery and account lead", ["Single point of contact and contract owner for PwC", "Programme management, discovery and solution design", "Configuration of workflows, agents, rules and roles", "Integrations, data migration and testing", "Training, change management and hypercare", "First- and second-line support with agreed SLAs"]);
    col(MX + 6.18, TINT, INK, "AIVeda", "Platform provider: Lira Unity and Lira LLM", ["Lira Unity platform, Lira LLM and the product roadmap", "Platform releases, security patches and fixes", "Hosting and operations of the SaaS environment (Model B)", "Third-line platform support to Appinventiv", "Platform security documentation and certifications"]);
    s.addText("PwC contracts with one party and has one escalation path. The partner split is managed by Appinventiv.", { x: MX, y: 6.35, w: CW, h: 0.35, fontSize: 11.5, italic: true, color: DEEP, margin: 0, isTextBox: true });
    note("Appinventiv vs AIVeda roles: confirm the commercial and delivery relationship (who contracts, who hosts SaaS, who provides L3) before sending.");
  }

  {
    const s = content("05  Delivery  ·  Support", "Support model: tiered support with defined response and resolution times (to be completed)");
    const tiers = [
      ["L1", "PwC service desk", "Password resets, access requests, how-to questions; logs tickets"],
      ["L2", "Appinventiv support", "Configuration issues, workflow and agent behaviour, integrations, data fixes"],
      ["L3", "AIVeda platform team", "Platform defects, model issues, releases and security patches"],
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
    const extra = [["Availability", "[ ]% monthly (Model B); hours of cover [ ]"], ["Releases", "[ ] per year, with notes and a test window"], ["Reviews", "Monthly service report; quarterly review"]];
    extra.forEach((e, i) => s.addText([{ text: e[0], options: { bold: true, color: INK, breakLine: true } }, { text: e[1], options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: 6.65 + i * 2.06, y: 4.55, w: 1.96, h: 1.0, fill: { color: TINT }, line: { color: TINT }, fontSize: 10.5, margin: 6, valign: "top", isTextBox: true }));
    s.addText("Support tiers and hours apply to both commercial models; Model A infrastructure support stays with PwC IT.", { x: MX, y: 6.55, w: CW, h: 0.3, fontSize: 10, italic: true, color: HEX.mute, margin: 0, isTextBox: true });
  }

  {
    const s = content("05  Delivery  ·  Risks", "Key risks and how we manage them");
    const rows = [
      ["Risk", "Mitigation", "Owner"],
      ["AI drafts are wrong or incomplete", "Placeholders, completeness check and mandatory human gates; Quality and Risk sampling", "Appinventiv · PwC Risk"],
      ["Confidential data crosses a Chinese wall", "Department and engagement scope, access-aware retrieval, audit of access; tested in UAT", "Appinventiv · PwC Risk"],
      ["Data residency or model hosting not acceptable", "Private Lira LLM; PwC-hosted option; Singapore region for SaaS", "AIVeda · PwC IT"],
      ["Migration quality (7 years of records)", "Profiling in discovery; reconciliation counts and samples signed off by PwC", "Appinventiv · PwC Tax"],
      ["Low adoption by teams", "Pilot department, champions, training, tray in daily use, management dashboards", "PwC Tax · Appinventiv"],
      ["Proposed items turn out to need build", "Resolved in discovery with price impact agreed before build", "Appinventiv"],
      ["Integration access delayed", "Access requests raised in discovery; test mailbox and DMS early", "PwC IT"],
      ["IRAS process or format changes", "Configuration change with versioning; no code release needed", "PwC Tax · Appinventiv"],
    ];
    table(s, rows, MX, 1.72, CW, [3.7, 6.2, 2.23], { fs: 11, rowH: 0.5 });
  }

  // ======================= 06 COMMERCIALS =======================
  section("06 Commercials");
  divider("06", "Commercial framework", "Two delivery models, PwC-hosted and SaaS. Figures are left blank for completion.");

  {
    const s = content("06  Commercials", "Two commercial models: PwC hosts the platform, or we run it for PwC as a service", "PwC-hosted and SaaS models");
    const rows = [
      ["Dimension", "Model A: PwC-hosted", "Model B: SaaS (managed by us)"],
      ["Where it runs", "PwC’s cloud tenancy or data centre (on-prem / VPC)", "Dedicated single-tenant environment in a Singapore region"],
      ["Infrastructure cost", "Borne by PwC", "Included in subscription"],
      ["Lira LLM hosting", "Inside PwC’s boundary", "Private instance in our managed environment"],
      ["Upgrades and patches", "Delivered by us; deployed in PwC change windows", "Applied by us with release notes and notice"],
      ["Security operations", "PwC SOC with our L3 support", "Our operations team, reporting to PwC"],
      ["Licensing basis", "Perpetual or term licence for 600 named users", "Per user per month (600 users), annual commitment"],
      ["Cost profile", "Higher up-front (CapEx) and annual support", "Predictable OpEx"],
      ["Time to go-live", "[__] weeks (depends on PwC infrastructure)", "[__] weeks"],
      ["Exit and data return", "Data stays with PwC", "Full export in open formats; certified deletion"],
    ];
    table(s, rows, MX, 1.72, CW, [2.6, 4.77, 4.76], { fs: 11, rowH: 0.42 });
    note("Commercial model structure (hosting regions, licence basis, responsibilities) to be confirmed before submission.");
  }

  {
    const s = content("06  Commercials  ·  Model A", "Model A: PwC-hosted, pricing template", "Commercial model 1");
    const rows = [
      ["#", "Component", "Basis", "Qty", "Unit price (SGD)", "Total (SGD)"],
      ["A0", "Discovery phase: configuration design and confirmation of proposed items", "Fixed fee, [  ] weeks", "1", "[  ]", "[  ]"],
      ["A1", "Lira Unity platform licence", "Named users", "600", "[  ]", "[  ]"],
      ["A2", "Lira LLM private deployment licence", "Per environment", "[  ]", "[  ]", "[  ]"],
      ["A3", "Implementation and configuration (workflows, agents, rules, roles)", "Fixed fee", "1", "[  ]", "[  ]"],
      ["A4", "Integrations (IRAS mailbox, DMS, SSO, others)", "Per integration", "[  ]", "[  ]", "[  ]"],
      ["A5", "Data migration (7 years, compliance data)", "Fixed fee", "1", "[  ]", "[  ]"],
      ["A6", "Training and change management", "Per session / train-the-trainer", "[  ]", "[  ]", "[  ]"],
      ["", { text: "One-time total", options: { bold: true, color: INK } }, "", "", "", { text: "[  ]", options: { bold: true, color: INK } }],
      ["A7", "Annual support and maintenance", "% of licence per year", "[  ]%", "", "[  ]"],
      ["A8", "Model updates and agent tuning", "Per year", "1", "[  ]", "[  ]"],
      ["", { text: "Recurring total (per year)", options: { bold: true, color: INK } }, "", "", "", { text: "[  ]", options: { bold: true, color: INK } }],
      ["", { text: "Infrastructure (PwC-borne, indicative sizing)", options: { italic: true } }, "Compute, GPU, storage", "", "", "[ for information ]"],
    ];
    table(s, rows, MX, 1.72, CW, [0.55, 5.3, 2.35, 0.9, 1.53, 1.5], { fs: 11, rowH: 0.35 });
    s.addText("Payment milestones: [  ]% on signing  ·  [  ]% on discovery sign-off  ·  [  ]% on UAT sign-off  ·  [  ]% on go-live  ·  support billed annually in advance", { x: MX, y: 6.5, w: CW, h: 0.3, fontSize: 11, color: GREY, margin: 0, isTextBox: true });
  }

  {
    const s = content("06  Commercials  ·  Model B", "Model B: SaaS, pricing template", "Commercial model 2");
    const rows = [
      ["#", "Component", "Basis", "Qty", "Unit price (SGD)", "Total per year (SGD)"],
      ["B1", "Lira Unity subscription", "Per user per month", "600", "[  ]", "[  ]"],
      ["B2", "Platform and hosting fee (dedicated tenant, Singapore region)", "Per year", "1", "[  ]", "[  ]"],
      ["B3", "AI usage allowance (Lira LLM tokens / agent runs)", "Included up to [  ] per month", "", "", "Included"],
      ["B4", "Usage above allowance", "Per [  ] tokens or runs", "As used", "[  ]", "[  ]"],
      ["B5", "Storage above [  ] TB", "Per TB per month", "As used", "[  ]", "[  ]"],
      ["", { text: "Recurring total (per year)", options: { bold: true, color: INK } }, "", "", "", { text: "[  ]", options: { bold: true, color: INK } }],
      ["B0", "Discovery phase: configuration design and confirmation of proposed items", "Fixed fee, [  ] weeks", "1", "[  ]", "[  ]"],
      ["B6", "Onboarding: implementation and configuration", "One-time", "1", "[  ]", "[  ]"],
      ["B7", "Data migration (7 years, compliance data)", "One-time", "1", "[  ]", "[  ]"],
      ["B8", "Integrations and training", "One-time", "1", "[  ]", "[  ]"],
      ["", { text: "One-time total", options: { bold: true, color: INK } }, "", "", "", { text: "[  ]", options: { bold: true, color: INK } }],
    ];
    table(s, rows, MX, 1.72, CW, [0.55, 5.3, 2.35, 0.9, 1.53, 1.5], { fs: 11, rowH: 0.35 });
    const tiers = [["Standard support", "Business hours SGT, P1 response [  ] h"], ["Premium support", "24×7 for P1, named manager, [  ]% uptime SLA"], ["Term options", "[  ]-year term; volume bands for > 600 users"]];
    tiers.forEach((t, i) => s.addText([{ text: t[0], options: { bold: true, color: INK, breakLine: true } }, { text: t[1], options: { color: GREY } }],
      { shape: pres.shapes.RECTANGLE, x: MX + i * 4.1, y: 6.33, w: 3.93, h: 0.56, fill: { color: TINT }, line: { color: TINT }, fontSize: 11, margin: 7, valign: "middle", isTextBox: true }));
  }

  {
    const s = content("06  Commercials", "Inclusions and exclusions (both models unless stated)");
    const inc = [
      "Discovery phase ([  ] weeks): workshops, configuration specification, resolution of every proposed item",
      "Lira Unity platform for 600 named PwC users; unlimited client contacts for approvals",
      "IRAS letter response workflow, configured for PwC roles, approvals and SLAs",
      "Three agents: Letter Intake, DMS Filing, Deadline Watch; plus Completeness Check",
      "RBAC set-up: departments, access roles, staff roles, Chinese-wall configuration",
      "Integrations: central IRAS mailbox, DMS (Nextcloud or SharePoint), SSO",
      "Client approval page with OTP; PwC-branded notifications",
      "Migration of 7 years of compliance data (~4,000 active records)",
      "UAT support, train-the-trainer, admin training and documentation",
      "Hypercare for [  ] weeks after go-live",
      "Configuration handover so PwC can make annual changes without us",
    ];
    const exc = [
      "Advisory data migration and advisory workflows",
      "Infrastructure, GPU and licences for third-party software (Model A)",
      "Direct electronic filing to IRAS (submission stays manual on myTax Portal)",
      "E-signature licences (DocuSign, Adobe Sign); Singpass onboarding",
      "Integrations beyond those listed; custom connectors",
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
    const s = content("06  Commercials", "Commercial assumptions and dependencies");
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

  // ======================= 07 NEXT STEPS =======================
  section("07 Next steps");
  {
    const s = content("07  Next steps", "Next steps: a decision from PwC, then discovery starts. No further demo sessions are needed");
    const steps = [
      ["Now", "Review this proposal", "Functional answers are in section 03. Technical answers (architecture, security, sizing for 600 users) follow in writing in section 04."],
      ["Decision", "Choose the model", "PwC-hosted or SaaS, the pilot department and the DMS target (Nextcloud or SharePoint)."],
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
    s.addText([{ text: "Decisions needed from PwC: ", options: { bold: true, color: INK } }, { text: "hosting model, pilot department, SSO provider, DMS target (Nextcloud or SharePoint), and owners for the discovery workshops.", options: { color: GREY } }],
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
