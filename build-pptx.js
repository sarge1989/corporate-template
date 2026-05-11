/**
 * CPF Slide Template — PowerPoint generator
 *
 * Run:  npm run build
 * Out:  CPF-Slide-Template.pptx (16 reusable layouts)
 *
 * All paths are resolved from this file's directory, so the project
 * folder is portable — copy it anywhere, run `npm install && npm run build`.
 */

const pptxgen = require("pptxgenjs");
const path = require("path");

// ─── CPF brand tokens ──────────────────────────────────────────────
const C = {
  green:        "045941",
  greenDeep:    "034735",
  greenDim:     "0B6B50",
  pineGreen:    "134F4E",
  turquoise:    "1AA594",
  lime:         "A5CF4C",
  limeInk:      "5B9A1D",
  orange:       "E69324",
  gold:         "FFE07F",
  mint:         "E8F1ED",
  paper:        "F3F7F4",
  surface:      "FFFFFF",
  fg:           "1A1A1A",
  fgSoft:       "3A3A3A",
  muted:        "6B6B6B",
  mutedOnDark:  "B7CDC2",
  border:       "D6E2DC",
  borderStrong: "B7CDC2"
};

const FONT      = "Roboto";
const FONT_MONO = "Roboto Mono";

// Logo assets — both 1707×1920 (aspect ratio 0.889 : 1, seal-shaped)
// `LOGO_GREEN` = green-on-transparent for light slides
// `LOGO_WHITE` = white-on-transparent (knock-out) for dark green slides
const LOGO_GREEN = path.join(__dirname, "logo-cpf-green.png");
const LOGO_WHITE = path.join(__dirname, "logo-cpf-white.png");
const LOGO_RATIO = 1707 / 1920;   // width / height — tall seal shape

// ─── Canvas ────────────────────────────────────────────────────────
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";   // 13.333" × 7.5" (modern 16:9)
pres.author  = "Central Provident Fund Board";
pres.company = "Central Provident Fund Board";
pres.title   = "CPF Presentation Template";
pres.subject = "Reusable CPF-branded slide template — 16 layouts";

const W = 13.333;
const H = 7.5;
const LM = 0.67;   // left margin
const RM = 0.67;   // right margin
const CW = W - LM - RM;
const TOTAL = 16;

// ─── Helpers ───────────────────────────────────────────────────────
const pad = (n) => String(n).padStart(2, "0");
const noLine = { color: "FFFFFF", width: 0, transparency: 100 };

function designBar(slide) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: W, h: 0.14,
    fill: { color: C.green }, line: noLine
  });
}

function motifDark(slide) {
  // 7 organic shapes in deeper green — subtle "abstract key" pattern
  const f = { color: C.greenDeep };
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: -2.0, y: -0.7, w: 11.8, h: 1.8, rectRadius: 0.9,  fill: f, line: noLine, rotate: -22 });
  slide.addShape(pres.shapes.OVAL,              { x: 10.6, y: 0.4,  w: 3.9,  h: 3.9,                    fill: f, line: noLine });
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.3,  y: 4.8,  w: 5.7,  h: 1.6, rectRadius: 0.8,  fill: f, line: noLine, rotate: 14  });
  slide.addShape(pres.shapes.OVAL,              { x: 1.4,  y: 5.4,  w: 2.5,  h: 2.5,                    fill: f, line: noLine });
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.7,  y: 5.6,  w: 5.7,  h: 1.4, rectRadius: 0.7,  fill: f, line: noLine, rotate: -8  });
  slide.addShape(pres.shapes.OVAL,              { x: 7.7,  y: 3.6,  w: 1.3,  h: 1.3,                    fill: f, line: noLine });
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 2.5,  y: 2.2,  w: 2.9,  h: 1.05, rectRadius: 0.5, fill: f, line: noLine, rotate: 40  });
}

function kicker(slide, text, x, y, opts = {}) {
  slide.addText(text, {
    x, y, w: opts.w || 6, h: 0.28,
    fontFace: FONT_MONO, fontSize: 9,
    color: opts.color || C.green,
    bold: opts.bold !== false ? true : false,
    charSpacing: 6,
    margin: 0
  });
}

function titleRule(slide, x, y, opts = {}) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: opts.w || 0.75, h: 0.04,
    fill: { color: opts.color || C.green },
    line: noLine
  });
}

function footer(slide, label, idx, opts = {}) {
  const col = opts.dark ? C.mutedOnDark : C.muted;
  slide.addText(label, {
    x: LM, y: 7.05, w: 6, h: 0.3,
    fontFace: FONT_MONO, fontSize: 8.5,
    color: col, charSpacing: 5, margin: 0
  });
  slide.addText(`${pad(idx)} / ${pad(TOTAL)}`, {
    x: W - 6 - RM, y: 7.05, w: 6, h: 0.3,
    fontFace: FONT_MONO, fontSize: 8.5,
    color: col, charSpacing: 5, align: "right", margin: 0
  });
}

function logoCorner(slide, where = "br", opts = {}) {
  // Seal logo: 1707×1920 source, displayed at 0.65" tall → ~0.578" wide
  const h = opts.h || 0.65;
  const w = h * LOGO_RATIO;
  const pos = {
    tr: { x: W - RM - w,       y: 0.4 },
    br: { x: W - RM - w,       y: H - 0.55 - h },
    bl: { x: LM,               y: H - 0.55 - h }
  }[where] || { x: W - RM - w, y: H - 0.55 - h };
  const asset = opts.variant === "white" ? LOGO_WHITE : LOGO_GREEN;
  slide.addImage({ path: asset, x: pos.x + (opts.dx || 0), y: pos.y + (opts.dy || 0), w, h });
}

function placeholderImage(slide, x, y, w, h, label = "Image · 16:10") {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: C.surface },
    line: { color: C.borderStrong, width: 1, dashType: "dash" }
  });
  // Centred "+" and label
  slide.addText("+", {
    x, y: y + h/2 - 0.55, w, h: 0.6,
    fontFace: FONT, fontSize: 36, color: C.borderStrong,
    align: "center", valign: "middle", margin: 0
  });
  slide.addText(label, {
    x, y: y + h/2 + 0.05, w, h: 0.35,
    fontFace: FONT_MONO, fontSize: 9, color: C.muted,
    align: "center", valign: "middle", charSpacing: 6, margin: 0
  });
}

function squareBullets(slide, items, x, y, w, h, opts = {}) {
  // pptxgenjs `bullet: true` uses default round bullets. We want green squares
  // matching the HTML version, so we draw small squares + indented text.
  const lineGap = opts.lineGap || 0.42;
  const fontSize = opts.fontSize || 14;
  const sq = 0.13;
  items.forEach((item, i) => {
    const yy = y + i * lineGap;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: x + 0.02, y: yy + 0.13, w: sq, h: sq,
      fill: { color: opts.bulletColor || C.green }, line: noLine
    });
    slide.addText(item, {
      x: x + 0.32, y: yy, w: w - 0.32, h: lineGap,
      fontFace: FONT, fontSize, color: C.fg,
      valign: "top", margin: 0
    });
  });
}

// ===================================================================
// SLIDE 1 · COVER
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.green };
  motifDark(s);
  kicker(s, "CENTRAL PROVIDENT FUND BOARD", LM, 0.9, { color: C.mutedOnDark, w: 8 });
  s.addText("[Presentation\nTitle Here]", {
    x: LM, y: 1.6, w: 11, h: 3.4,
    fontFace: FONT, fontSize: 64, bold: true, color: "FFFFFF",
    valign: "top", margin: 0, charSpacing: -1
  });
  titleRule(s, LM, 5.2, { color: "FFFFFF", w: 0.9 });
  s.addText("[Subtitle or one-line context — Roboto Light, sets up the deck in a single sentence.]", {
    x: LM, y: 5.4, w: 9, h: 0.8,
    fontFace: FONT, fontSize: 18, color: "E8F1ED",
    italic: false, margin: 0, valign: "top"
  });
  logoCorner(s, "br", { variant: "white", dy: -0.55 });
  // Bottom mint band
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: H - 0.55, w: W, h: 0.55,
    fill: { color: C.mint }, line: noLine
  });
  s.addText("[Speaker · Department]   ·   [Month YYYY]", {
    x: LM, y: H - 0.5, w: 8, h: 0.4,
    fontFace: FONT_MONO, fontSize: 9, color: C.muted,
    charSpacing: 6, valign: "middle", margin: 0
  });
}

// ===================================================================
// SLIDE 2 · SECTION DIVIDER
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  kicker(s, "CHAPTER 01", LM, 1.3);
  s.addText("[Section Title\nGoes Here]", {
    x: LM, y: 1.75, w: 11, h: 2.9,
    fontFace: FONT, fontSize: 56, bold: true, color: C.green,
    valign: "top", margin: 0, charSpacing: -0.5
  });
  titleRule(s, LM, 4.55, { w: 0.9 });
  s.addText("[One-line description of what this section covers — keep it under 18 words.]", {
    x: LM, y: 4.75, w: 8.5, h: 0.7,
    fontFace: FONT, fontSize: 18, color: C.fgSoft, margin: 0, valign: "top"
  });
  logoCorner(s, "tr");
  // Bottom dark green band with motif
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: H - 1.7, w: W, h: 1.7, fill: { color: C.green }, line: noLine });
  // small motif strokes on the band
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: -1, y: H - 1.4, w: 7.5, h: 1.2, rectRadius: 0.6, fill: { color: C.greenDeep }, line: noLine, rotate: -8 });
  s.addShape(pres.shapes.OVAL, { x: 9.5, y: H - 1.5, w: 1.6, h: 1.6, fill: { color: C.greenDeep }, line: noLine });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 11, y: H - 1.1, w: 3, h: 0.9, rectRadius: 0.45, fill: { color: C.greenDeep }, line: noLine, rotate: 12 });
  footer(s, "[Chapter 01]", 2, { dark: true });
  // footer text in white on the band
  s.addText("[Chapter 01]", { x: LM, y: 7.05, w: 6, h: 0.3, fontFace: FONT_MONO, fontSize: 8.5, color: "FFFFFF", charSpacing: 5, margin: 0 });
  s.addText(`${pad(2)} / ${pad(TOTAL)}`, { x: W - 6 - RM, y: 7.05, w: 6, h: 0.3, fontFace: FONT_MONO, fontSize: 8.5, color: "FFFFFF", charSpacing: 5, align: "right", margin: 0 });
}

// ===================================================================
// SLIDE 3 · TITLE + BULLETS
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "SECTION TITLE", LM, 0.55);
  s.addText("[Subject heading — clear, specific, 4–10 words]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 30, bold: true, color: C.green, margin: 0, valign: "top"
  });
  s.addText("[Optional lead paragraph that sets up the bullets below. Keep it under three lines so the eye drops to the list quickly.]", {
    x: LM, y: 1.85, w: 11, h: 0.9,
    fontFace: FONT, fontSize: 15, color: C.fgSoft, margin: 0, valign: "top"
  });
  squareBullets(s, [
    "[First key point — make each bullet a complete thought, not a fragment.]",
    "[Second key point — keep parallel grammatical structure across bullets.]",
    "[Third key point — aim for 5–9 bullets max; if more, split into two slides.]",
    "[Fourth key point — front-load the noun so the eye scans the left edge.]",
    "[Fifth key point — close on the most important or actionable item.]"
  ], LM, 3.05, CW, 4, { lineGap: 0.6, fontSize: 15 });
  footer(s, "[Section Title]", 3);
}

// ===================================================================
// SLIDE 4 · CONTENT LEFT, IMAGE RIGHT (60/40)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "CONTENT + IMAGE", LM, 0.55);
  s.addText("[Subject heading on the left, visual anchor on the right]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const gap = 0.45;
  const lw = CW * 0.58 - gap/2;
  const rw = CW * 0.42 - gap/2;
  const colY = 2.1;
  // left column
  s.addText("[Lead paragraph that introduces the visual. State the *why* the image matters, not what it depicts.]", {
    x: LM, y: colY, w: lw, h: 1.2,
    fontFace: FONT, fontSize: 14, color: C.fgSoft, margin: 0, valign: "top"
  });
  squareBullets(s, [
    "[First supporting point related to the visual.]",
    "[Second supporting point — keep the list short here, the image carries weight.]",
    "[Third supporting point — most decisive takeaway.]"
  ], LM, colY + 1.4, lw, 3, { lineGap: 0.55, fontSize: 14 });
  // right column image placeholder, 16:10
  const imgX = LM + lw + gap;
  const imgH = rw * 10/16;
  placeholderImage(s, imgX, colY, rw, imgH);
  footer(s, "[Section Title]", 4);
}

// ===================================================================
// SLIDE 5 · IMAGE LEFT, CONTENT RIGHT (40/60)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "IMAGE + CONTENT", LM, 0.55);
  s.addText("[Mirror of the previous layout — image first, content second]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const gap = 0.45;
  const lw = CW * 0.42 - gap/2;
  const rw = CW * 0.58 - gap/2;
  const colY = 2.1;
  const imgH = lw * 10/16;
  placeholderImage(s, LM, colY, lw, imgH);
  // right column
  const txtX = LM + lw + gap;
  s.addText("[Use this variant when the image is the entry point — the visual sets the context and the text elaborates.]", {
    x: txtX, y: colY, w: rw, h: 1.2,
    fontFace: FONT, fontSize: 14, color: C.fgSoft, margin: 0, valign: "top"
  });
  squareBullets(s, [
    "[First point.]",
    "[Second point.]",
    "[Third point.]",
    "[Fourth point — close on takeaway.]"
  ], txtX, colY + 1.4, rw, 3, { lineGap: 0.55, fontSize: 14 });
  footer(s, "[Section Title]", 5);
}

// ===================================================================
// SLIDE 6 · BIG STAT (DARK)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.green };
  motifDark(s);
  kicker(s, "SINGLE-STAT CALLOUT", LM, 0.9, { color: C.mutedOnDark });
  s.addText("[METRIC LABEL · UPPERCASE MONO]", {
    x: LM, y: 1.8, w: 8, h: 0.35,
    fontFace: FONT_MONO, fontSize: 12, color: "E8F1ED", charSpacing: 8, margin: 0
  });
  // Big number + unit as two separate text boxes for precise control over kerning
  s.addText("87", {
    x: LM, y: 2.05, w: 6.5, h: 3.1,
    fontFace: FONT, fontSize: 170, bold: true, color: "FFFFFF",
    valign: "top", margin: 0, charSpacing: -8
  });
  s.addText("%", {
    x: LM + 4.5, y: 2.5, w: 2.5, h: 2.5,
    fontFace: FONT, fontSize: 84, color: "B7CDC2",
    valign: "top", margin: 0
  });
  s.addText("[One-sentence note explaining what this number measures, the time window, and the source. Keep it factual — no superlatives.]", {
    x: LM, y: 5.7, w: 10, h: 1.1,
    fontFace: FONT, fontSize: 16, color: "E8F1ED", margin: 0, valign: "top"
  });
  logoCorner(s, "br", { variant: "white", dy: -0.55 });
  footer(s, "[Section Title]", 6, { dark: true });
}

// ===================================================================
// SLIDE 7 · KPI DASHBOARD (4 stats)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "KEY INDICATORS", LM, 0.55);
  s.addText("[Quarterly performance at a glance]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const gridY = 2.4;
  const gridH = 3.6;
  // top + bottom rules
  s.addShape(pres.shapes.LINE, { x: LM, y: gridY, w: CW, h: 0, line: { color: C.border, width: 1 } });
  s.addShape(pres.shapes.LINE, { x: LM, y: gridY + gridH, w: CW, h: 0, line: { color: C.border, width: 1 } });
  const cw = CW / 4;
  const kpis = [
    { label: "METRIC A", num: "4.2", unit: "M",  color: C.green,     note: "[Brief context for this metric — what it measures and the trend.]" },
    { label: "METRIC B", num: "68",  unit: "%",  color: C.pineGreen, note: "[Brief context — keep all four notes the same length for visual rhythm.]" },
    { label: "METRIC C", num: "$3.1",unit: "B",  color: C.turquoise, note: "[Brief context for this metric.]" },
    { label: "METRIC D", num: "+12", unit: "%",  color: C.orange,    note: "[Brief context — use orange/lime for movement indicators.]" }
  ];
  kpis.forEach((k, i) => {
    const x = LM + i * cw;
    // vertical separator (between columns only)
    if (i > 0) {
      s.addShape(pres.shapes.RECTANGLE, { x: x - 0.005, y: gridY + 0.35, w: 0.01, h: gridH - 0.7, fill: { color: C.border }, line: noLine });
    }
    s.addText(k.label, {
      x: x + 0.32, y: gridY + 0.45, w: cw - 0.45, h: 0.3,
      fontFace: FONT_MONO, fontSize: 10, color: C.muted, charSpacing: 7, margin: 0
    });
    // Number + unit as two separate aligned boxes — number left-anchored, unit follows
    s.addText(k.num, {
      x: x + 0.32, y: gridY + 0.85, w: cw - 0.45, h: 1.4,
      fontFace: FONT, fontSize: 56, bold: true, color: k.color,
      valign: "top", margin: 0, charSpacing: -1
    });
    // Estimate number width to place unit: roughly 0.55" per digit at 56pt bold
    const numChars = k.num.length;
    const numW = numChars * 0.46;
    s.addText(k.unit, {
      x: x + 0.32 + numW + 0.05, y: gridY + 1.18, w: 1.4, h: 0.6,
      fontFace: FONT, fontSize: 22, color: C.fgSoft, valign: "top", margin: 0
    });
    s.addText(k.note, {
      x: x + 0.32, y: gridY + 2.5, w: cw - 0.45, h: 1.1,
      fontFace: FONT, fontSize: 11, color: C.fgSoft, margin: 0, valign: "top"
    });
  });
  s.addText("SOURCE: [agency name] · period [Month YYYY – Month YYYY]", {
    x: LM, y: gridY + gridH + 0.25, w: 10, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9, color: C.muted, charSpacing: 6, margin: 0
  });
  footer(s, "[Section Title]", 7);
}

// ===================================================================
// SLIDE 8 · TWO-COLUMN COMPARISON
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "COMPARISON", LM, 0.55);
  s.addText("[Before & after — or option A vs option B]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const gridY = 2.4;
  const gridH = 4.2;
  s.addShape(pres.shapes.LINE, { x: LM, y: gridY, w: CW, h: 0, line: { color: C.border, width: 1 } });
  s.addShape(pres.shapes.LINE, { x: LM, y: gridY + gridH, w: CW, h: 0, line: { color: C.border, width: 1 } });
  s.addShape(pres.shapes.LINE, { x: LM + CW/2, y: gridY + 0.3, w: 0, h: gridH - 0.6, line: { color: C.border, width: 1 } });

  // BEFORE
  const colX1 = LM + 0.4;
  s.addText("BEFORE · TODAY", {
    x: colX1, y: gridY + 0.4, w: CW/2 - 0.5, h: 0.3,
    fontFace: FONT_MONO, fontSize: 10, color: C.muted, charSpacing: 7, margin: 0
  });
  s.addText("[Current state]", {
    x: colX1, y: gridY + 0.8, w: CW/2 - 0.5, h: 0.7,
    fontFace: FONT, fontSize: 26, bold: true, color: C.muted, margin: 0, valign: "top"
  });
  s.addText("[One-line characterisation of the status quo.]", {
    x: colX1, y: gridY + 1.55, w: CW/2 - 0.5, h: 0.5,
    fontFace: FONT, fontSize: 13, color: C.fgSoft, margin: 0, valign: "top"
  });
  ["[First pain point or limitation.]","[Second pain point.]","[Third pain point.]","[Fourth observation.]"].forEach((item, i) => {
    const yy = gridY + 2.2 + i * 0.42;
    s.addText("—", { x: colX1, y: yy, w: 0.25, h: 0.4, fontFace: FONT, fontSize: 13, color: C.muted, bold: true, margin: 0 });
    s.addText(item, { x: colX1 + 0.28, y: yy, w: CW/2 - 0.7, h: 0.4, fontFace: FONT, fontSize: 12.5, color: C.fgSoft, margin: 0 });
  });

  // AFTER
  const colX2 = LM + CW/2 + 0.4;
  s.addText("AFTER · PROPOSED", {
    x: colX2, y: gridY + 0.4, w: CW/2 - 0.5, h: 0.3,
    fontFace: FONT_MONO, fontSize: 10, color: C.muted, charSpacing: 7, margin: 0
  });
  s.addText("[Proposed state]", {
    x: colX2, y: gridY + 0.8, w: CW/2 - 0.5, h: 0.7,
    fontFace: FONT, fontSize: 26, bold: true, color: C.green, margin: 0, valign: "top"
  });
  s.addText("[One-line characterisation of the improved state.]", {
    x: colX2, y: gridY + 1.55, w: CW/2 - 0.5, h: 0.5,
    fontFace: FONT, fontSize: 13, color: C.fgSoft, margin: 0, valign: "top"
  });
  ["[First benefit or improvement.]","[Second benefit.]","[Third benefit.]","[Fourth — close on the most decisive change.]"].forEach((item, i) => {
    const yy = gridY + 2.2 + i * 0.42;
    s.addText("+", { x: colX2, y: yy, w: 0.25, h: 0.4, fontFace: FONT, fontSize: 14, color: C.green, bold: true, margin: 0 });
    s.addText(item, { x: colX2 + 0.28, y: yy, w: CW/2 - 0.7, h: 0.4, fontFace: FONT, fontSize: 12.5, color: C.fg, margin: 0 });
  });
  footer(s, "[Section Title]", 8);
}

// ===================================================================
// SLIDE 9 · TIMELINE (5 milestones)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "TIMELINE", LM, 0.55);
  s.addText("[Programme milestones · 2020 to today]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const railY = 3.2;
  // Horizontal rail
  s.addShape(pres.shapes.LINE, { x: LM + 0.2, y: railY, w: CW - 0.4, h: 0, line: { color: C.borderStrong, width: 2 } });
  const milestones = [
    { yr: "2020", t: "[Milestone A]", d: "[One-sentence description of what happened and why it mattered.]" },
    { yr: "2021", t: "[Milestone B]", d: "[One-sentence description.]" },
    { yr: "2023", t: "[Milestone C]", d: "[One-sentence description.]" },
    { yr: "2025", t: "[Milestone D]", d: "[One-sentence description.]" },
    { yr: "2026", t: "[Milestone E]", d: "[Today — close with the most recent or upcoming step.]" }
  ];
  const stepW = (CW - 0.4) / 5;
  milestones.forEach((m, i) => {
    const cx = LM + 0.2 + stepW * (i + 0.5);
    // Dot on rail
    s.addShape(pres.shapes.OVAL, {
      x: cx - 0.13, y: railY - 0.13, w: 0.26, h: 0.26,
      fill: { color: C.green }, line: { color: C.mint, width: 3 }
    });
    // outer ring
    s.addShape(pres.shapes.OVAL, {
      x: cx - 0.20, y: railY - 0.20, w: 0.40, h: 0.40,
      fill: { type: "solid", color: C.surface, transparency: 100 },
      line: { color: C.green, width: 1.5 }
    });
    // Year
    s.addText(m.yr, {
      x: cx - stepW/2 + 0.1, y: railY + 0.35, w: stepW - 0.2, h: 0.5,
      fontFace: FONT, fontSize: 22, bold: true, color: C.green, align: "center", margin: 0, valign: "top"
    });
    // Title
    s.addText(m.t, {
      x: cx - stepW/2 + 0.1, y: railY + 0.95, w: stepW - 0.2, h: 0.6,
      fontFace: FONT, fontSize: 14, bold: true, color: C.fg, align: "center", margin: 0, valign: "top"
    });
    // Description
    s.addText(m.d, {
      x: cx - stepW/2 + 0.1, y: railY + 1.55, w: stepW - 0.2, h: 1.4,
      fontFace: FONT, fontSize: 11, color: C.fgSoft, align: "center", margin: 0, valign: "top"
    });
  });
  footer(s, "[Section Title]", 9);
}

// ===================================================================
// SLIDE 10 · QUOTE (DARK)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.green };
  motifDark(s);
  // Big opening quote mark — sits ABOVE the body, doesn't overlap
  s.addText("“", {
    x: LM, y: 0.6, w: 2, h: 1.6,
    fontFace: FONT, fontSize: 140, bold: true, color: C.lime,
    margin: 0, valign: "top"
  });
  s.addText("[A short, striking quote — under 25 words. Keep it specific and avoid corporate platitudes. Italic Roboto Light works at this size.]", {
    x: LM, y: 2.3, w: CW, h: 3.0,
    fontFace: FONT, fontSize: 34, italic: true, color: "FFFFFF",
    valign: "top", margin: 0, charSpacing: -0.5
  });
  // Attribution row
  s.addText("[FULL NAME]", {
    x: LM, y: 5.7, w: 4.5, h: 0.4,
    fontFace: FONT, fontSize: 16, bold: true, color: "FFFFFF", margin: 0, valign: "middle"
  });
  s.addShape(pres.shapes.LINE, { x: LM + 4.6, y: 5.9, w: 0.4, h: 0, line: { color: "B7CDC2", width: 1 } });
  s.addText("[TITLE · DEPARTMENT OR ORGANISATION]", {
    x: LM + 5.1, y: 5.7, w: 6, h: 0.4,
    fontFace: FONT_MONO, fontSize: 10, color: "B7CDC2", charSpacing: 6, margin: 0, valign: "middle"
  });
  logoCorner(s, "br", { variant: "white", dy: -0.55 });
  footer(s, "[Section Title]", 10, { dark: true });
}

// ===================================================================
// SLIDE 11 · PROCESS PIPELINE (5 steps)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "PROCESS", LM, 0.55);
  s.addText("[End-to-end workflow · 5 stages]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const steps = [
    { n: "01", t: "[Discover]", d: "[One-line description of what happens in this stage.]" },
    { n: "02", t: "[Design]",   d: "[One-line description.]" },
    { n: "03", t: "[Build]",    d: "[One-line description.]" },
    { n: "04", t: "[Deploy]",   d: "[One-line description.]" },
    { n: "05", t: "[Iterate]",  d: "[One-line description — close on the loop-back step.]" }
  ];
  const stepGap = 0.22;
  const stepW = (CW - stepGap * 4) / 5;
  const stepY = 2.7;
  const stepH = 3.6;
  steps.forEach((st, i) => {
    const x = LM + i * (stepW + stepGap);
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: stepY, w: stepW, h: stepH,
      fill: { color: C.surface }, line: { color: C.border, width: 1 }
    });
    s.addText(st.n, {
      x: x + 0.28, y: stepY + 0.4, w: stepW - 0.5, h: 0.65,
      fontFace: FONT, fontSize: 26, bold: true, color: C.green, margin: 0, valign: "top"
    });
    s.addText(st.t, {
      x: x + 0.28, y: stepY + 1.15, w: stepW - 0.5, h: 0.6,
      fontFace: FONT, fontSize: 16, bold: true, color: C.fg, margin: 0, valign: "top"
    });
    s.addText(st.d, {
      x: x + 0.28, y: stepY + 1.85, w: stepW - 0.5, h: 1.5,
      fontFace: FONT, fontSize: 11, color: C.fgSoft, margin: 0, valign: "top"
    });
    // Chevron between steps
    if (i < steps.length - 1) {
      s.addText("›", {
        x: x + stepW - 0.05, y: stepY + stepH/2 - 0.35, w: 0.4, h: 0.7,
        fontFace: FONT, fontSize: 28, color: C.borderStrong, align: "center", valign: "middle", margin: 0
      });
    }
  });
  footer(s, "[Section Title]", 11);
}

// ===================================================================
// SLIDE 12 · DATA TABLE
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "DATA TABLE", LM, 0.55);
  s.addText("[Comparative figures · period A vs period B]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const opts = {
    x: LM, y: 2.4, w: CW, colW: [3.2, 1.9, 1.9, 2.1, 2.9],
    fontFace: FONT, fontSize: 12, color: C.fg,
    border: { type: "none" }, margin: 0.08
  };
  const headStyle = { fontFace: FONT_MONO, fontSize: 10, color: C.muted, bold: true,
    fill: { color: C.mint }, valign: "bottom",
    border: [{ type: "none" }, { type: "none" }, { pt: 2, color: C.green }, { type: "none" }],
    margin: [0.15, 0.1, 0.15, 0.1] };
  const rowB = { fill: { color: C.mint },
    border: [{ type: "none" }, { type: "none" }, { pt: 1, color: C.border }, { type: "none" }],
    margin: [0.15, 0.1, 0.15, 0.1] };
  const labelCell = { ...rowB, color: C.green, bold: true };
  const numCell   = { ...rowB, align: "right" };
  const totRowB   = { fill: { color: C.paper }, bold: true,
    border: [{ pt: 2, color: C.green }, { type: "none" }, { type: "none" }, { type: "none" }],
    margin: [0.15, 0.1, 0.15, 0.1] };
  const data = [
    [
      { text: "CATEGORY",     options: { ...headStyle, charSpacing: 6 } },
      { text: "[2024]",       options: { ...headStyle, align: "right", charSpacing: 6 } },
      { text: "[2025]",       options: { ...headStyle, align: "right", charSpacing: 6 } },
      { text: "CHANGE",       options: { ...headStyle, align: "right", charSpacing: 6 } },
      { text: "NOTES",        options: { ...headStyle, charSpacing: 6 } }
    ],
    [
      { text: "[Row label A]", options: labelCell },
      { text: "1,240",          options: numCell },
      { text: "1,418",          options: numCell },
      { text: "+14.4%",         options: { ...numCell, color: C.green, bold: true } },
      { text: "[Short note for this row]", options: rowB }
    ],
    [
      { text: "[Row label B]", options: labelCell },
      { text: "862",            options: numCell },
      { text: "901",            options: numCell },
      { text: "+4.5%",          options: { ...numCell, color: C.green, bold: true } },
      { text: "[Short note]",   options: rowB }
    ],
    [
      { text: "[Row label C]", options: labelCell },
      { text: "534",            options: numCell },
      { text: "612",            options: numCell },
      { text: "+14.6%",         options: { ...numCell, color: C.green, bold: true } },
      { text: "[Short note]",   options: rowB }
    ],
    [
      { text: "[Row label D]", options: labelCell },
      { text: "412",            options: numCell },
      { text: "386",            options: numCell },
      { text: "−6.3%",     options: { ...numCell, color: C.orange, bold: true } },
      { text: "[Short note]",   options: rowB }
    ],
    [
      { text: "TOTAL",         options: { ...totRowB, color: C.green, charSpacing: 6 } },
      { text: "3,048",          options: { ...totRowB, align: "right" } },
      { text: "3,317",          options: { ...totRowB, align: "right" } },
      { text: "+8.8%",          options: { ...totRowB, align: "right", color: C.green } },
      { text: "[Summary note]", options: totRowB }
    ]
  ];
  s.addTable(data, opts);
  s.addText("SOURCE: [agency / database] · figures in [units]", {
    x: LM, y: 6.5, w: 10, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9, color: C.muted, charSpacing: 6, margin: 0
  });
  footer(s, "[Section Title]", 12);
}

// ===================================================================
// SLIDE 13 · ORG CHART
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "ORGANISATION", LM, 0.55);
  s.addText("[Team structure · as at Month YYYY]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  // Top node
  const topY = 2.3;
  const topW = 4.6;
  const topH = 1.15;
  const topX = (W - topW) / 2;
  s.addShape(pres.shapes.RECTANGLE, {
    x: topX, y: topY, w: topW, h: topH,
    fill: { color: C.green }, line: noLine
  });
  s.addText("LEAD", {
    x: topX, y: topY + 0.18, w: topW, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9, color: "B7CDC2", charSpacing: 6, align: "center", margin: 0
  });
  s.addText("[Top Role Title]", {
    x: topX, y: topY + 0.42, w: topW, h: 0.4,
    fontFace: FONT, fontSize: 16, bold: true, color: "FFFFFF", align: "center", margin: 0
  });
  s.addText("[Name or function description]", {
    x: topX, y: topY + 0.78, w: topW, h: 0.3,
    fontFace: FONT, fontSize: 11, color: "E8F1ED", align: "center", margin: 0
  });
  // Connector vertical — use thin RECTANGLE for reliable cross-renderer rendering
  const connTopY = topY + topH;
  const horiY = 4.5;
  const connStroke = 0.018;   // ~1.3pt visual line
  s.addShape(pres.shapes.RECTANGLE, {
    x: W/2 - connStroke/2, y: connTopY, w: connStroke, h: horiY - connTopY,
    fill: { color: C.borderStrong }, line: noLine
  });
  // Children setup
  const childY = 4.8;
  const childH = 1.7;
  const subCount = 4;
  const subGap = 0.25;
  const subTotalW = CW * 0.86;
  const subW = (subTotalW - subGap * (subCount - 1)) / subCount;
  const subStartX = (W - subTotalW) / 2;
  const firstCx = subStartX + subW / 2;
  const lastCx  = subStartX + subTotalW - subW / 2;
  // Horizontal bus — drawn as thin rectangle so endpoints render cleanly
  s.addShape(pres.shapes.RECTANGLE, {
    x: firstCx - connStroke/2, y: horiY - connStroke/2,
    w: (lastCx - firstCx) + connStroke, h: connStroke,
    fill: { color: C.borderStrong }, line: noLine
  });
  const children = [
    { t: "[Sub-team A]", d: "[Function summary]" },
    { t: "[Sub-team B]", d: "[Function summary]" },
    { t: "[Sub-team C]", d: "[Function summary]" },
    { t: "[Sub-team D]", d: "[Function summary]" }
  ];
  children.forEach((c, i) => {
    const x = subStartX + i * (subW + subGap);
    const cx = x + subW / 2;
    // vertical drop from horizontal bus to top of card
    s.addShape(pres.shapes.RECTANGLE, {
      x: cx - connStroke/2, y: horiY, w: connStroke, h: childY - horiY,
      fill: { color: C.borderStrong }, line: noLine
    });
    // Top accent rule (3pt green)
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: childY, w: subW, h: 0.045,
      fill: { color: C.green }, line: noLine
    });
    // card body
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: childY + 0.045, w: subW, h: childH - 0.045,
      fill: { color: C.surface }, line: { color: C.border, width: 1 }
    });
    s.addText("LEAD", {
      x, y: childY + 0.25, w: subW, h: 0.3,
      fontFace: FONT_MONO, fontSize: 8.5, color: C.muted, charSpacing: 6, align: "center", margin: 0
    });
    s.addText(c.t, {
      x: x + 0.1, y: childY + 0.6, w: subW - 0.2, h: 0.5,
      fontFace: FONT, fontSize: 14, bold: true, color: C.fg, align: "center", margin: 0
    });
    s.addText(c.d, {
      x: x + 0.1, y: childY + 1.05, w: subW - 0.2, h: 0.5,
      fontFace: FONT, fontSize: 11, color: C.fgSoft, align: "center", margin: 0
    });
  });
  footer(s, "[Section Title]", 13);
}

// ===================================================================
// SLIDE 14 · SIDEBAR BULLETS (5/7 split)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.mint };
  designBar(s);
  kicker(s, "SPOTLIGHT", LM, 0.55);
  s.addText("[Sidebar-accent layout for emphasis]", {
    x: LM, y: 0.9, w: 12, h: 0.7,
    fontFace: FONT, fontSize: 28, bold: true, color: C.green, margin: 0, valign: "top"
  });
  const panelY = 2.3;
  const panelH = 4.4;
  const sideW = CW * 5/12;
  const mainW = CW * 7/12;
  // Side panel (dark green) — kept clean, no inside motif so text stays uninterrupted
  s.addShape(pres.shapes.RECTANGLE, {
    x: LM, y: panelY, w: sideW, h: panelH,
    fill: { color: C.green }, line: noLine
  });
  // Single restrained motif element tucked into the bottom-right corner of the side panel
  s.addShape(pres.shapes.OVAL, {
    x: LM + sideW - 0.6, y: panelY + panelH - 0.6, w: 1.6, h: 1.6,
    fill: { color: C.greenDeep }, line: noLine
  });
  // Side content
  s.addText("WHY THIS MATTERS", {
    x: LM + 0.4, y: panelY + 0.4, w: sideW - 0.8, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9.5, color: C.lime, charSpacing: 7, margin: 0
  });
  s.addText("[Headline framing the takeaway]", {
    x: LM + 0.4, y: panelY + 0.8, w: sideW - 0.8, h: 1.6,
    fontFace: FONT, fontSize: 26, bold: true, color: "FFFFFF", margin: 0, valign: "top"
  });
  titleRule(s, LM + 0.4, panelY + 2.5, { color: "FFFFFF", w: 0.6 });
  s.addText("[Short paragraph that sets the stakes — what's at risk, what's the opportunity, who's affected.]", {
    x: LM + 0.4, y: panelY + 2.7, w: sideW - 0.8, h: 1.5,
    fontFace: FONT, fontSize: 13, color: "E8F1ED", margin: 0, valign: "top"
  });
  // Main panel (white)
  s.addShape(pres.shapes.RECTANGLE, {
    x: LM + sideW, y: panelY, w: mainW, h: panelH,
    fill: { color: C.surface }, line: { color: C.border, width: 1 }
  });
  s.addText("Key points", {
    x: LM + sideW + 0.4, y: panelY + 0.4, w: mainW - 0.8, h: 0.45,
    fontFace: FONT, fontSize: 18, bold: true, color: C.green, margin: 0
  });
  squareBullets(s, [
    "[Bullet 1 — the most important supporting fact.]",
    "[Bullet 2 — secondary supporting fact or example.]",
    "[Bullet 3 — third reinforcement.]",
    "[Bullet 4 — fourth supporting point.]",
    "[Bullet 5 — closing recommendation or call to action.]"
  ], LM + sideW + 0.4, panelY + 1.05, mainW - 0.8, 3.2, { lineGap: 0.55, fontSize: 13 });
  footer(s, "[Section Title]", 14);
}

// ===================================================================
// SLIDE 15 · FULL-BLEED IMAGE (DARK)
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.greenDeep };
  motifDark(s);
  // Dashed placeholder frame — sits inside the footer band so it never crosses the page numbers
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.35, y: 0.35, w: W - 0.7, h: 6.4,
    fill: { type: "solid", color: "FFFFFF", transparency: 100 },
    line: { color: "8FA89C", width: 1.5, dashType: "dash" }
  });
  // "+" plus a label, centered
  s.addText("+", {
    x: 0, y: H/2 - 1.1, w: W, h: 1.1,
    fontFace: FONT, fontSize: 64, color: "8FA89C",
    align: "center", valign: "middle", margin: 0
  });
  s.addText("FULL-BLEED IMAGE · 1920 × 1080 · OBJECT-FIT: COVER", {
    x: 0, y: H/2 + 0.05, w: W, h: 0.5,
    fontFace: FONT_MONO, fontSize: 12, color: "8FA89C", charSpacing: 8, align: "center", margin: 0
  });
  // Caption box bottom-left, dark green semi-translucent
  const cap = { x: LM, y: 4.6, w: 6.5, h: 1.85 };
  s.addShape(pres.shapes.RECTANGLE, {
    x: cap.x, y: cap.y, w: cap.w, h: cap.h,
    fill: { color: C.green, transparency: 15 }, line: noLine
  });
  s.addText("IMAGE & CAPTION", {
    x: cap.x + 0.35, y: cap.y + 0.3, w: cap.w - 0.7, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9.5, color: C.lime, charSpacing: 7, margin: 0
  });
  s.addText("[Caption headline — name the place, the moment, or the takeaway.]", {
    x: cap.x + 0.35, y: cap.y + 0.65, w: cap.w - 0.7, h: 0.85,
    fontFace: FONT, fontSize: 22, bold: true, color: "FFFFFF", margin: 0, valign: "top"
  });
  s.addText("PHOTO: [CREDIT] · [YEAR]", {
    x: cap.x + 0.35, y: cap.y + 1.5, w: cap.w - 0.7, h: 0.3,
    fontFace: FONT_MONO, fontSize: 9, color: "B7CDC2", charSpacing: 6, margin: 0
  });
  logoCorner(s, "tr", { variant: "white" });
  footer(s, "[Section Title]", 15, { dark: true });
}

// ===================================================================
// SLIDE 16 · THANK YOU / Q&A
// ===================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.green };
  motifDark(s);
  s.addText("THANK YOU", {
    x: 0, y: 1.8, w: W, h: 0.4,
    fontFace: FONT_MONO, fontSize: 12, color: C.lime, charSpacing: 9, align: "center", margin: 0
  });
  s.addText("[Q & A]", {
    x: 0, y: 2.3, w: W, h: 2.2,
    fontFace: FONT, fontSize: 96, bold: true, color: "FFFFFF", align: "center", margin: 0, charSpacing: -1
  });
  // centered title rule
  s.addShape(pres.shapes.RECTANGLE, { x: W/2 - 0.45, y: 4.55, w: 0.9, h: 0.045, fill: { color: "FFFFFF" }, line: noLine });
  s.addText("[Optional closing line — a thank-you note, a call to action, or a question to seed discussion.]", {
    x: 2, y: 4.8, w: W - 4, h: 0.6,
    fontFace: FONT, fontSize: 16, color: "E8F1ED", align: "center", margin: 0
  });
  // Contact row
  const contacts = [
    { lbl: "SPEAKER",    val: "[Full Name]" },
    { lbl: "EMAIL",      val: "[name@cpf.gov.sg]" },
    { lbl: "DEPARTMENT", val: "[Group · Division]" }
  ];
  const cy = 5.95;
  const colW = 3.4;
  const cStart = (W - colW * contacts.length) / 2;
  contacts.forEach((c, i) => {
    const cx = cStart + i * colW;
    s.addText(c.lbl, {
      x: cx, y: cy, w: colW, h: 0.3,
      fontFace: FONT_MONO, fontSize: 8.5, color: "8FA89C", charSpacing: 7, align: "center", margin: 0
    });
    s.addText(c.val, {
      x: cx, y: cy + 0.32, w: colW, h: 0.4,
      fontFace: FONT, fontSize: 13, color: "FFFFFF", align: "center", margin: 0
    });
  });
  // Centred logo above contacts — keeps the 3-column symmetry intact
  {
    const lh = 0.45, lw = lh * LOGO_RATIO;
    s.addImage({ path: LOGO_WHITE, x: (W - lw) / 2, y: 5.45, w: lw, h: lh });
  }
  footer(s, "cpf.gov.sg", 16, { dark: true });
}

// ─── Write file ────────────────────────────────────────────────────
const outFile = path.join(__dirname, "CPF-Slide-Template.pptx");
pres.writeFile({ fileName: outFile }).then(() => {
  console.log("✔ Wrote " + outFile);
});
