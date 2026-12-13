// build_deck.js
// 12-minute Chinese lesson deck: 感知机为什么解决不了异或问题
// Run: node build_deck.js  -> writes ./deck.pptx

const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./apply_theme.js");

// ---------------------------------------------------------------------------
// Theme
// ---------------------------------------------------------------------------
const THEME = {
  name: "XOR Lesson",
  headFontFace: "Noto Sans CJK SC",
  bodyFontFace: "Noto Sans CJK SC",
  colors: {
    dk1: "1F2733",
    lt1: "FFFFFF",
    dk2: "3A4757",
    lt2: "EEF2F7",
    accent1: "2E6F8E", // deep teal-blue
    accent2: "C0563B", // terracotta
    accent3: "E0A32E", // amber
    accent4: "6E8B3D", // olive
    accent5: "6B5B95", // muted purple
    accent6: "B85042", // brick
    hlink: "2E6F8E",
    folHlink: "6B5B95",
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3 x 7.5
pres.author = "课件作者";
pres.company = "大学一年级 · 人工智能导论";
pres.title = "感知机为什么解决不了异或问题";
pres.subject = "感知机与线性可分性";

const C = pres.SchemeColor; // scheme colors resolve after applyTheme

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
const FONT_H = THEME.headFontFace;
const FONT_B = THEME.bodyFontFace;

const W = 13.3,
  H = 7.5;
const M = 0.6; // outer margin
const CONTENT_TOP = 1.55;
const CONTENT_BOTTOM = 6.85;

function sectionTitle(slide, text, opts) {
  opts = opts || {};
  slide.addText(text, {
    x: M,
    y: 0.45,
    w: W - 2 * M,
    h: 0.75,
    fontFace: FONT_H,
    fontSize: opts.fontSize || 30,
    bold: true,
    color: C.text1,
    align: "left",
    valign: "middle",
    margin: 0,
    isTextBox: true,
    objectName: "sectionTitle",
  });
}

// Content slide chrome: title + subtle footer rule text (no stripes)
function contentSlide(title, sectionTitleName) {
  const s = pres.addSlide(sectionTitleName ? { masterName: "content", sectionTitle: sectionTitleName } : { masterName: "content" });
  s.addText(title, { placeholder: "title" });
  return s;
}

function caption(slide, text, x, y, w, h, opts) {
  opts = opts || {};
  slide.addText(text, {
    x, y, w, h: h || 0.3,
    fontFace: opts.fontFace || FONT_B,
    fontSize: opts.fontSize || 11,
    color: opts.color || C.text2,
    italic: opts.italic === undefined ? true : opts.italic,
    align: opts.align || "left",
    valign: "middle",
    margin: 0,
    isTextBox: true,
    objectName: opts.objectName || "caption",
  });
}

// ---------------------------------------------------------------------------
// Masters / layouts
// ---------------------------------------------------------------------------
function registerLayouts() {
  // TITLE
  pres.defineSlideMaster({
    title: "titleDark",
    background: { color: C.background2 },
    objects: [
      {
        rect: {
          x: 0, y: 0, w: W, h: H,
          fill: { color: C.background2 },
          line: { color: C.background2 },
        },
      },
    ],
    slideNumber: { x: W - 0.85, y: H - 0.5, w: 0.5, h: 0.3, color: C.background1, fontSize: 10, fontFace: FONT_B, align: "right" },
  });

  // SECTION DIVIDER (dark)
  pres.defineSlideMaster({
    title: "sectionDark",
    background: { color: C.background2 },
    objects: [],
    slideNumber: { x: W - 0.85, y: H - 0.5, w: 0.5, h: 0.3, color: C.background1, fontSize: 10, fontFace: FONT_B, align: "right" },
  });

  // CONTENT (light) with placeholders
  pres.defineSlideMaster({
    title: "content",
    background: { color: C.background1 },
    margin: [M, 0.3, 0.5, 0.3],
    objects: [
      // footer thin text
      {
        text: {
          text: "感知机与异或问题 · 人工智能导论",
          options: {
            x: M, y: H - 0.52, w: 6, h: 0.32,
            fontFace: FONT_B, fontSize: 9, color: C.text2,
            align: "left", valign: "middle", margin: 0,
            objectName: "footerText",
          },
        },
      },
    ],
    placeholders: {
      title: {
        x: M, y: 0.42, w: W - 2 * M, h: 0.72,
        fontFace: FONT_H, fontSize: 28, bold: true, color: C.text1,
        align: "left", valign: "middle", margin: 0, isTextBox: true,
      },
      body: {
        x: M, y: CONTENT_TOP, w: W - 2 * M, h: CONTENT_BOTTOM - CONTENT_TOP,
        fontFace: FONT_B, fontSize: 16, color: C.text1,
        align: "left", valign: "top", margin: 0, isTextBox: true,
      },
    },
    slideNumber: { x: W - 0.85, y: H - 0.52, w: 0.5, h: 0.32, color: C.text2, fontSize: 10, fontFace: FONT_B, align: "right" },
  });
}

// ---------------------------------------------------------------------------
// Notes helper
// ---------------------------------------------------------------------------
function setNotes(slide, text) {
  slide.addNotes(text);
}

// ---------------------------------------------------------------------------
// Slide 1 — Hook (title slide, dark)
// ---------------------------------------------------------------------------
function slide1() {
  const s = pres.addSlide({ masterName: "titleDark" });

  // small kicker
  s.addText("人工智能导论 · 12 分钟微课", {
    x: M + 0.05, y: 0.7, w: 8, h: 0.35,
    fontFace: FONT_B, fontSize: 13, color: C.background1, charSpacing: 2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "kicker",
  });

  s.addText("感知机为什么解决不了\n异或问题？", {
    x: M + 0.05, y: 1.55, w: 9.4, h: 2.5,
    fontFace: FONT_H, fontSize: 46, bold: true, color: C.background1,
    align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.15,
    isTextBox: true, objectName: "mainTitle",
  });

  // hook line
  s.addText("两个独立开关，恰有一个打开时灯亮——", {
    x: M + 0.05, y: 4.55, w: 9.4, h: 0.5,
    fontFace: FONT_B, fontSize: 18, color: C.lt2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "hookLine1",
  });
  s.addText("能用一个“判断总分是否达标”的单元解决吗？", {
    x: M + 0.05, y: 5.15, w: 9.4, h: 0.5,
    fontFace: FONT_B, fontSize: 18, bold: true, color: C.accent3,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "hookLine2",
  });

  // Visual motif: two-switch + bulb icon composed of shapes
  // panel
  s.addShape(pres.ShapeType.roundRect, {
    x: 10.15, y: 1.75, w: 2.45, h: 3.9,
    rectRadius: 0.12,
    fill: { color: C.dk2 },
    line: { color: C.background1, width: 1, transparency: 40 },
    objectName: "switchPanel",
  });

  // two switches (vertical toggles)
  drawSwitch(s, 10.55, 2.15, false, "开关 A");
  drawSwitch(s, 11.63, 2.15, true, "开关 B");

  // bulb
  const bx = 10.9, by = 4.35, br = 0.42;
  s.addShape(pres.ShapeType.ellipse, {
    x: bx, y: by, w: br * 2, h: br * 2,
    fill: { color: C.accent3 },
    line: { color: C.background1, width: 1.5 },
    objectName: "bulbGlow",
  });
  s.addShape(pres.ShapeType.ellipse, {
    x: bx + 0.12, y: by + 0.12, w: (br - 0.12) * 2, h: (br - 0.12) * 2,
    fill: { color: C.lt2, transparency: 10 },
    line: { color: C.accent3, width: 0, transparency: 100 },
    objectName: "bulbGlass",
  });
  s.addShape(pres.ShapeType.rect, {
    x: bx + 0.22, y: by + br * 2 + 0.02, w: 0.4, h: 0.18,
    fill: { color: C.accent3 },
    line: { color: C.background1, width: 1 },
    objectName: "bulbBase",
  });
  s.addText("灯亮", {
    x: 10.55, y: 5.55, w: 1.65, h: 0.3,
    fontFace: FONT_B, fontSize: 11, color: C.lt2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "bulbLabel",
  });

  setNotes(s, [
    "【开场 · 约 1.5 分钟】",
    "同学们好。先看一个生活场景：楼道里有两个独立开关，规定“恰有一个打开时灯亮”。",
    "也就是说，要么只开 A，要么只开 B；两个都开，或者两个都关，灯都不亮。",
    "问题：能不能只用一个“把所有输入加权求和、超过阈值就亮”的单元，来实现这个规则？",
    "这种单元就是感知机的基本形态：累加器 + 阈值判断。",
    "先不急着回答，我们把开关抽象成 0 和 1 两个输入，看看这个规则到底长什么样。",
  ].join("\n"));
}

function drawSwitch(slide, x, y, on, label) {
  // track
  slide.addShape(pres.ShapeType.roundRect, {
    x: x, y: y, w: 0.44, h: 1.02,
    rectRadius: 0.22,
    fill: { color: on ? C.accent2 : C.dk1 },
    line: { color: C.background1, width: 1, transparency: 30 },
    objectName: label + "Track",
  });
  // knob
  const knobY = on ? y + 0.56 : y + 0.06;
  slide.addShape(pres.ShapeType.ellipse, {
    x: x + 0.06, y: knobY, w: 0.32, h: 0.32,
    fill: { color: C.lt2 },
    line: { color: C.background1, width: 1 },
    objectName: label + "Knob",
  });
  slide.addText(label, {
    x: x - 0.2, y: y - 0.34, w: 0.85, h: 0.28,
    fontFace: FONT_B, fontSize: 10, color: C.lt2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: label + "Label",
  });
}

// ---------------------------------------------------------------------------
// Slide 2 — XOR definition
// ---------------------------------------------------------------------------
function slide2() {
  const s = contentSlide("两个 0/1 输入，异或 = “不同则 1”", undefined);

  // Left: definition card
  s.addShape(pres.ShapeType.roundRect, {
    x: M, y: CONTENT_TOP, w: 6.4, h: 4.9,
    rectRadius: 0.12,
    fill: { color: C.background2 },
    line: { color: C.background2, width: 0 },
    objectName: "definitionCard",
  });

  s.addText([
    { text: "输入：", options: { bold: true } },
    { text: "x₁, x₂ ∈ {0, 1}" },
  ], {
    x: M + 0.35, y: CONTENT_TOP + 0.35, w: 5.7, h: 0.45,
    fontFace: FONT_B, fontSize: 18, color: C.text1, margin: 0, valign: "middle",
    isTextBox: true, objectName: "defInput",
  });

  s.addText([
    { text: "异或 XOR：", options: { bold: true, color: C.accent2 } },
    { text: "二者不同 → 1；相同 → 0", options: { color: C.text1 } },
  ], {
    x: M + 0.35, y: CONTENT_TOP + 0.95, w: 5.7, h: 0.85,
    fontFace: FONT_B, fontSize: 18, color: C.text1, margin: 0, valign: "top",
    lineSpacingMultiple: 1.2, isTextBox: true, objectName: "defRule",
  });

  // mini mapping pairs
  const pairs = [
    { a: "0", b: "0", y: "0", diff: false },
    { a: "0", b: "1", y: "1", diff: true },
    { a: "1", b: "0", y: "1", diff: true },
    { a: "1", b: "1", y: "0", diff: false },
  ];
  const px0 = M + 0.35, py0 = CONTENT_TOP + 2.0;
  s.addText("开关对照：", {
    x: px0, y: py0, w: 2.0, h: 0.32,
    fontFace: FONT_B, fontSize: 12, bold: true, color: C.text2, margin: 0, valign: "middle",
    isTextBox: true, objectName: "pairHeading",
  });
  const chipW = 1.35, chipH = 0.55, gapX = 0.14, gapY = 0.14;
  pairs.forEach((p, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const cx = px0 + col * (chipW + gapX);
    const cy = py0 + 0.45 + row * (chipH + gapY);
    s.addShape(pres.ShapeType.roundRect, {
      x: cx, y: cy, w: chipW, h: chipH, rectRadius: 0.10,
      fill: { color: p.diff ? C.accent2 : C.lt2, transparency: p.diff ? 0 : 0 },
      line: { color: C.dk2, width: 0.75, transparency: p.diff ? 0 : 30 },
      objectName: "switchChip" + i,
    });
    s.addText(`${p.a} ${p.b}  →  ${p.y}`, {
      x: cx, y: cy, w: chipW, h: chipH,
      fontFace: FONT_B, fontSize: 14, bold: true,
      color: p.diff ? C.background1 : C.text1,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: "switchChipText" + i,
    });
    if (p.diff) {
      s.addText("灯亮", {
        x: cx + chipW + 0.04, y: cy, w: 0.5, h: chipH,
        fontFace: FONT_B, fontSize: 10, color: C.accent2, align: "left", valign: "middle",
        margin: 0, isTextBox: true, objectName: "chipLit" + i,
      });
    }
  });

  // Right: big formula
  s.addShape(pres.ShapeType.roundRect, {
    x: 7.2, y: CONTENT_TOP, w: W - M - 7.2, h: 4.9,
    rectRadius: 0.12,
    fill: { color: C.accent1 },
    line: { color: C.accent1, width: 0 },
    objectName: "formulaCard",
  });
  s.addText("XOR(x₁, x₂) = x₁ ⊕ x₂", {
    x: 7.45, y: CONTENT_TOP + 0.55, w: 5.3, h: 0.7,
    fontFace: FONT_H, fontSize: 26, bold: true, color: C.background1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "xorFormula",
  });
  s.addText("等价写法：", {
    x: 7.45, y: CONTENT_TOP + 1.55, w: 5.3, h: 0.35,
    fontFace: FONT_B, fontSize: 13, color: C.lt2, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "xorEqLabel",
  });
  s.addText("(x₁ + x₂) mod 2", {
    x: 7.45, y: CONTENT_TOP + 1.95, w: 5.3, h: 0.6,
    fontFace: FONT_H, fontSize: 22, bold: true, color: C.accent3,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "xorAlt",
  });
  s.addText("也可以写成｜x₁ − x₂｜", {
    x: 7.45, y: CONTENT_TOP + 2.6, w: 5.3, h: 0.4,
    fontFace: FONT_B, fontSize: 15, color: C.background1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "xorAlt2",
  });
  // key insight box
  s.addShape(pres.ShapeType.roundRect, {
    x: 7.45, y: CONTENT_TOP + 3.25, w: 5.3, h: 1.35, rectRadius: 0.10,
    fill: { color: C.background2, transparency: 100, }, // invisible
    line: { color: C.lt2, width: 1.25 },
    objectName: "xorNoteBox",
  });
  s.addText("关键：输入相同 → 输出 0；输入不同 → 输出 1。\n这是“比较”而非“求和”。", {
    x: 7.62, y: CONTENT_TOP + 3.35, w: 4.95, h: 1.15,
    fontFace: FONT_B, fontSize: 13, color: C.background1, align: "left", valign: "middle",
    margin: 0, lineSpacingMultiple: 1.15, isTextBox: true, objectName: "xorNote",
  });

  setNotes(s, [
    "【约 1.5 分钟】",
    "把两个开关抽象成两个输入 x₁、x₂，每个只能取 0（关）或 1（开）。",
    "异或规则：两个输入不同（一开一关）时输出 1，灯亮；两个输入相同（都关或都开）时输出 0，灯灭。",
    "这也是密码学和数字电路里最常见的“不相等的检测”。它可以写成 x₁⊕x₂，或 (x₁+x₂) mod 2，或 ｜x₁−x₂｜。",
    "要留意：它是“比较”关系，而不是“求和是否超过某个数”的关系。这一点后面会成为关键。",
    "下面把它写成一张真值表，看看这四个点。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 3 — Truth table (native table)
// ---------------------------------------------------------------------------
function slide3() {
  const s = contentSlide("真值表：四行依次 000、011、101、110", undefined);

  s.addText("按行读作“x₁ x₂ → XOR”，恰好四种输入组合。", {
    x: M, y: CONTENT_TOP, w: W - 2 * M, h: 0.4,
    fontFace: FONT_B, fontSize: 14, color: C.text2, italic: true,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "ttIntro",
  });

  const rows = [
    [{ text: "行", options: { bold: true } },
     { text: "x₁", options: { bold: true } },
     { text: "x₂", options: { bold: true } },
     { text: "XOR", options: { bold: true } }],
    [{ text: "1" }, { text: "0" }, { text: "0" }, { text: "0" }],
    [{ text: "2" }, { text: "0" }, { text: "1" }, { text: "1" }],
    [{ text: "3" }, { text: "1" }, { text: "0" }, { text: "1" }],
    [{ text: "4" }, { text: "1" }, { text: "1" }, { text: "0" }],
  ];

  const tblX = 1.9, tblY = CONTENT_TOP + 0.65, tblW = 6.0;
  const colW = [1.0, 1.4, 1.4, 1.6];

  s.addTable(rows, {
    x: tblX, y: tblY, w: tblW,
    colW: colW,
    rowH: 0.72,
    border: { type: "solid", pt: 1, color: C.dk2 },
    fill: { color: C.background1 },
    fontFace: FONT_B, fontSize: 20, color: C.text1,
    align: "center", valign: "middle",
    firstRowEma: false,
    objectName: "xorTruthTable",
    autoPage: false,
  });

  // highlight the two "1" rows with a small marker (icons/chevrons)
  s.addShape(pres.ShapeType.chevron, {
    x: tblX - 0.55, y: tblY + 2 * 0.72 + 0.12, w: 0.4, h: 0.48,
    fill: { color: C.accent2 },
    line: { color: C.accent2, width: 0 },
    objectName: "rowMark2",
  });
  s.addShape(pres.ShapeType.chevron, {
    x: tblX - 0.55, y: tblY + 3 * 0.72 + 0.12, w: 0.4, h: 0.48,
    fill: { color: C.accent2 },
    line: { color: C.accent2, width: 0 },
    objectName: "rowMark3",
  });

  // Right explanation
  s.addText("读表要点", {
    x: 8.7, y: CONTENT_TOP + 0.6, w: 4.0, h: 0.4,
    fontFace: FONT_H, fontSize: 18, bold: true, color: C.accent1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "ttReadHead",
  });
  s.addText([
    { text: "• 四个样本：", options: { bold: true } },
    { text: "00、01、10、11。", options: {} },
    { text: "\n• 正例（输出 1）：", options: { bold: true, breakLine: false } },
    { text: "01 与 10 —— 一行一列的开与关。", options: {} },
    { text: "\n• 负例（输出 0）：", options: { bold: true, breakLine: false } },
    { text: "00 与 11 —— 两个都关、两个都开。", options: {} },
  ], {
    x: 8.7, y: CONTENT_TOP + 1.1, w: 4.1, h: 2.6,
    fontFace: FONT_B, fontSize: 15, color: C.text1, align: "left", valign: "top",
    margin: 0, lineSpacingMultiple: 1.25, isTextBox: true, objectName: "ttReadBody",
    paraSpaceAfter: 6,
  });
  s.addShape(pres.ShapeType.roundRect, {
    x: 8.7, y: CONTENT_TOP + 3.75, w: 4.1, h: 1.0, rectRadius: 0.10,
    fill: { color: C.accent3, transparency: 82 },
    line: { color: C.accent3, width: 1 },
    objectName: "ttNoteBox",
  });
  s.addText("这是一张完全对称的表：交换 x₁ 与 x₂，输出不变。", {
    x: 8.85, y: CONTENT_TOP + 3.85, w: 3.8, h: 0.8,
    fontFace: FONT_B, fontSize: 13, color: C.text1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "ttNote",
  });

  setNotes(s, [
    "【约 1 分钟】",
    "把刚才的开关情景整理成真值表。四行依次是 00→0、01→1、10→1、11→0。",
    "读法：前两列是两个输入，最后一列是 XOR 输出。",
    "可以看到表沿对角线对称：把 x₁ 和 x₂ 互换，输出不变。",
    "也可以说，XOR 是“两输入是否不同”的判断，两个正例恰好在一行一列的位置上交错排列。",
    "下一张，我们把这四行画成平面上的四个点。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 4 — Plot the four points
// ---------------------------------------------------------------------------
function slide4() {
  const s = contentSlide("在平面上看这四个点：类别不能只靠颜色", undefined);

  // Plot panel
  const px = 1.4, py = 1.5, pw = 5.6, ph = 4.7;
  // grid backdrop
  s.addShape(pres.ShapeType.rect, {
    x: px, y: py, w: pw, h: ph,
    fill: { color: C.background2 },
    line: { color: C.dk2, width: 1 },
    objectName: "plotBackground",
  });

  // axes: unit square from (0,0) to (1,1) mapped inside panel with padding
  const padL = 0.75, padB = 0.7, padT = 0.3, padR = 0.3;
  const ox = px + padL, oy = py + ph - padB; // origin position
  const unit = (pw - padL - padR); // pixels per unit (x)
  const unitY = (ph - padT - padB);
  const ux = unit, uy = unitY;
  const toX = (v) => ox + v * ux;
  const toY = (v) => oy - v * uy;

  // axis lines
  s.addShape(pres.ShapeType.line, {
    x: ox, y: oy, w: ux + 0.25, h: 0,
    line: { color: C.text1, width: 1.5 },
    objectName: "xAxis",
  });
  s.addShape(pres.ShapeType.line, {
    x: ox, y: oy, w: 0, h: -(uy + 0.25),
    line: { color: C.text1, width: 1.5 },
    objectName: "yAxis",
  });
  // axis labels
  s.addText("x₁", {
    x: ox + ux + 0.05, y: oy - 0.2, w: 0.5, h: 0.3,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.text1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "xAxisLabel",
  });
  s.addText("x₂", {
    x: ox - 0.55, y: oy - uy - 0.55, w: 0.5, h: 0.3,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.text1, align: "right", valign: "middle",
    margin: 0, isTextBox: true, objectName: "yAxisLabel",
  });

  // ticks 0 and 1
  [0, 1].forEach((v, i) => {
    s.addShape(pres.ShapeType.line, {
      x: toX(v), y: oy + 0.05, w: 0, h: 0.14,
      line: { color: C.text2, width: 1 },
      objectName: "xTick" + i,
    });
    s.addText(String(v), {
      x: toX(v) - 0.2, y: oy + 0.18, w: 0.4, h: 0.28,
      fontFace: FONT_B, fontSize: 11, color: C.text2, align: "center", valign: "middle",
      margin: 0, isTextBox: true, objectName: "xTickLabel" + i,
    });
  });
  [0, 1].forEach((v, i) => {
    s.addShape(pres.ShapeType.line, {
      x: ox - 0.05, y: toY(v), w: -0.14, h: 0,
      line: { color: C.text2, width: 1 },
      objectName: "yTick" + i,
    });
    s.addText(String(v), {
      x: ox - 0.62, y: toY(v) - 0.14, w: 0.4, h: 0.28,
      fontFace: FONT_B, fontSize: 11, color: C.text2, align: "right", valign: "middle",
      margin: 0, isTextBox: true, objectName: "yTickLabel" + i,
    });
  });

  // points with distinct markers + labels (not color-only)
  const pts = [
    { x: 0, y: 0, cls: 0, label: "00 → 0", shape: pres.ShapeType.ellipse },
    { x: 1, y: 0, cls: 1, label: "10 → 1", shape: pres.ShapeType.rect },
    { x: 0, y: 1, cls: 1, label: "01 → 1", shape: pres.ShapeType.rect },
    { x: 1, y: 1, cls: 0, label: "11 → 0", shape: pres.ShapeType.ellipse },
  ];
  const r = 0.16;
  pts.forEach((p, i) => {
    const cx = toX(p.x), cy = toY(p.y);
    // marker: squares = class 1, circles = class 0; also add ring for class 0
    s.addShape(p.shape, {
      x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
      fill: { color: p.cls ? C.accent2 : C.accent1 },
      line: { color: C.background1, width: 2 },
      objectName: "pointMarker" + i,
    });
    if (p.cls === 0) {
      // inner hole to distinguish hollow circles
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - 0.05, y: cy - 0.05, w: 0.10, h: 0.10,
        fill: { color: C.background2 },
        line: { color: C.background2, width: 0 },
        objectName: "pointHole" + i,
      });
    }
    s.addText(p.label, {
      x: cx + 0.20, y: cy - 0.16, w: 1.3, h: 0.32,
      fontFace: FONT_B, fontSize: 12, bold: true, color: C.text1,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
      objectName: "pointLabel" + i,
    });
  });

  // right: legend + teaching notes as shapes/text
  const rx = 7.5;
  s.addText("图例（形状 + 标签，不依赖颜色）", {
    x: rx, y: CONTENT_TOP, w: 5.6, h: 0.4,
    fontFace: FONT_H, fontSize: 16, bold: true, color: C.accent1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "legendHeader",
  });

  // legend rows
  const lgY = CONTENT_TOP + 0.6;
  const rowH = 0.55;
  // class 1 = square
  s.addShape(pres.ShapeType.rect, {
    x: rx + 0.05, y: lgY + 0.1, w: 0.3, h: 0.3,
    fill: { color: C.accent2 }, line: { color: C.background1, width: 1.5 },
    objectName: "legendSq",
  });
  s.addText("方块：正例 XOR = 1（01、10）", {
    x: rx + 0.55, y: lgY, w: 5.0, h: 0.5,
    fontFace: FONT_B, fontSize: 14, color: C.text1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "legendSqText",
  });
  // class 0 = ring
  s.addShape(pres.ShapeType.ellipse, {
    x: rx + 0.05, y: lgY + rowH + 0.1, w: 0.3, h: 0.3,
    fill: { color: C.accent1 }, line: { color: C.background1, width: 1.5 },
    objectName: "legendRing",
  });
  s.addShape(pres.ShapeType.ellipse, {
    x: rx + 0.125, y: lgY + rowH + 0.175, w: 0.16, h: 0.16,
    fill: { color: C.background2 }, line: { color: C.background2, width: 0 },
    objectName: "legendRingHole",
  });
  s.addText("空心圆：负例 XOR = 0（00、11）", {
    x: rx + 0.55, y: lgY + rowH, w: 5.0, h: 0.5,
    fontFace: FONT_B, fontSize: 14, color: C.text1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "legendRingText",
  });

  // teaching prompt box
  s.addShape(pres.ShapeType.roundRect, {
    x: rx, y: lgY + rowH * 2 + 0.6, w: 5.6, h: 2.35, rectRadius: 0.12,
    fill: { color: C.accent1, transparency: 88 },
    line: { color: C.accent1, width: 1 },
    objectName: "promptBox",
  });
  s.addText("先观察，再回答", {
    x: rx + 0.2, y: lgY + rowH * 2 + 0.7, w: 5.2, h: 0.35,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.accent1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "promptHead",
  });
  s.addText([
    { text: "• 两个正例在一条对角上。", options: {} },
    { text: "\n• 两个负例在另一条对角上。", options: {} },
    { text: "\n• 试着画一条直线，把方块与空心圆分开。", options: {} },
    { text: "\n• 想一想：这条线存在吗？", options: { bold: true, color: C.accent2 } },
  ], {
    x: rx + 0.2, y: lgY + rowH * 2 + 1.1, w: 5.2, h: 1.75,
    fontFace: FONT_B, fontSize: 14, color: C.text1, align: "left", valign: "top",
    margin: 0, lineSpacingMultiple: 1.25, isTextBox: true, objectName: "promptBody",
  });

  setNotes(s, [
    "【约 1.5 分钟】",
    "把输入当作平面上的坐标：横轴 x₁，纵轴 x₂。四个样本就是四个点：(0,0)、（1,0）、（0,1）、（1,1）。",
    "注意，真实数据里输入可以取其他值；这里只讲这四个点，是为了看清可行性的边界。",
    "类别区分不只用颜色：正例 01、10 画成实心方块，负例 00、11 画成空心圆，并都带标签。",
    "请同学们在草稿纸上点这四个点，试着用一条直线把两类分开。",
    "你会发现一个很有规律的位置关系：两个正例在一行一列上交错，两个负例占据另外两个角。",
    "下一张，我们就来看为什么这种摆放会让“一条直线分开”不可能。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 5 — Why no line separates them
// ---------------------------------------------------------------------------
function slide5() {
  const s = contentSlide("为什么一条直线一定分不开？", undefined);

  // Left: small plot with midpoint argument
  const px = 0.6, py = 1.5, pw = 5.2, ph = 4.85;
  s.addShape(pres.ShapeType.rect, {
    x: px, y: py, w: pw, h: ph,
    fill: { color: C.background2 },
    line: { color: C.dk2, width: 1 },
    objectName: "midPlotBg",
  });
  const padL = 0.7, padB = 0.6, padT = 0.35, padR = 0.35;
  const ox = px + padL, oy = py + ph - padB;
  const ux = pw - padL - padR, uy = ph - padT - padB;
  const toX = (v) => ox + v * ux;
  const toY = (v) => oy - v * uy;

  // axes
  s.addShape(pres.ShapeType.line, { x: ox, y: oy, w: ux, h: 0, line: { color: C.text1, width: 1.2 }, objectName: "midXAxis" });
  s.addShape(pres.ShapeType.line, { x: ox, y: oy, w: 0, h: -uy, line: { color: C.text1, width: 1.2 }, objectName: "midYAxis" });

  // two same-class segments: 00--11 (class 0) and 01--10 (class 1)
  // draw 00–11 diagonal
  s.addShape(pres.ShapeType.line, {
    x: toX(0), y: toY(0), w: toX(1) - toX(0), h: toY(1) - toY(0),
    line: { color: C.accent1, width: 2.5, dashType: "dash" },
    objectName: "segNeg",
  });
  s.addShape(pres.ShapeType.line, {
    x: toX(0), y: toY(1), w: toX(1) - toX(0), h: toY(0) - toY(1),
    line: { color: C.accent2, width: 2.5, dashType: "dash" },
    objectName: "segPos",
  });

  const mk = (x, y, cls, name) => {
    const cx = toX(x), cy = toY(y), r = 0.15;
    if (cls === 1) {
      s.addShape(pres.ShapeType.rect, {
        x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
        fill: { color: C.accent2 }, line: { color: C.background1, width: 1.5 },
        objectName: name,
      });
    } else {
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
        fill: { color: C.accent1 }, line: { color: C.background1, width: 1.5 },
        objectName: name,
      });
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - 0.05, y: cy - 0.05, w: 0.10, h: 0.10,
        fill: { color: C.background2 }, line: { color: C.background2, width: 0 },
        objectName: name + "Hole",
      });
    }
  };
  mk(0, 0, 0, "midPt00");
  mk(1, 1, 0, "midPt11");
  mk(0, 1, 1, "midPt01");
  mk(1, 0, 1, "midPt10");

  // midpoint of both segments = (0.5, 0.5)
  const mx = toX(0.5), my = toY(0.5);
  s.addShape(pres.ShapeType.ellipse, {
    x: mx - 0.22, y: my - 0.22, w: 0.44, h: 0.44,
    fill: { color: C.background2, transparency: 55 },
    line: { color: C.accent3, width: 2 },
    objectName: "midpointRing",
  });
  s.addShape(pres.ShapeType.ellipse, {
    x: mx - 0.07, y: my - 0.07, w: 0.14, h: 0.14,
    fill: { color: C.accent3 }, line: { color: C.accent3, width: 0 },
    objectName: "midpointDot",
  });
  s.addText("(0.5, 0.5)", {
    x: mx + 0.28, y: my - 0.55, w: 1.5, h: 0.3,
    fontFace: FONT_B, fontSize: 12, bold: true, color: C.accent3,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "midpointLabel",
  });
  s.addText("两条同名线段的中点重合", {
    x: mx + 0.28, y: my - 0.25, w: 2.4, h: 0.3,
    fontFace: FONT_B, fontSize: 11, italic: true, color: C.text2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "midpointSub",
  });

  // labels near points
  s.addText("00", { x: toX(0) - 0.35, y: toY(0) + 0.17, w: 0.5, h: 0.28, fontFace: FONT_B, fontSize: 11, color: C.text2, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "lbl00" });
  s.addText("11", { x: toX(1) + 0.08, y: toY(1) - 0.3, w: 0.5, h: 0.28, fontFace: FONT_B, fontSize: 11, color: C.text2, align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "lbl11" });
  s.addText("01", { x: toX(0) - 0.35, y: toY(1) - 0.3, w: 0.5, h: 0.28, fontFace: FONT_B, fontSize: 11, color: C.text2, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "lbl01" });
  s.addText("10", { x: toX(1) + 0.08, y: toY(0) + 0.17, w: 0.5, h: 0.28, fontFace: FONT_B, fontSize: 11, color: C.text2, align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "lbl10" });

  // Right: perceptron rule + proof
  const rx = 6.1, rw = W - M - rx;
  s.addShape(pres.ShapeType.roundRect, {
    x: rx, y: CONTENT_TOP, w: rw, h: 1.1, rectRadius: 0.10,
    fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 },
    objectName: "ruleBox",
  });
  s.addText("感知机：当且仅当  w₁x₁ + w₂x₂ + b ≥ 0  时输出 1", {
    x: rx + 0.2, y: CONTENT_TOP, w: rw - 0.4, h: 1.1,
    fontFace: FONT_H, fontSize: 17, bold: true, color: C.background1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "perceptronRule",
  });

  s.addText("反证法：假设存在一条能分开两类之直线", {
    x: rx, y: CONTENT_TOP + 1.35, w: rw, h: 0.35,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.accent2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "proofHead",
  });

  const steps = [
    { num: "1", text: "01 与 10 是正例，均须严格满足 f ≥ 0；00 与 11 是负例，均须严格满足 f < 0。" },
    { num: "2", text: "00 与 11 的中点是 (0.5, 0.5)；01 与 10 的中点也是 (0.5, 0.5)。" },
    { num: "3", text: "f 是仿射的：f(中点) = 端点得分之平均。因此中点得分同时满足“非负”与“严格负”。" },
    { num: "4", text: "矛盾。故不存在这样一条直线，感知机也无从划分 XOR。" },
  ];
  const sy = CONTENT_TOP + 1.8;
  steps.forEach((st, i) => {
    const y = sy + i * 0.9;
    s.addShape(pres.ShapeType.ellipse, {
      x: rx + 0.05, y: y + 0.15, w: 0.42, h: 0.42,
      fill: { color: i === 3 ? C.accent2 : C.accent1 },
      line: { color: C.background1, width: 1.5 },
      objectName: "proofStepCircle" + i,
    });
    s.addText(st.num, {
      x: rx + 0.05, y: y + 0.15, w: 0.42, h: 0.42,
      fontFace: FONT_H, fontSize: 14, bold: true, color: C.background1,
      align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "proofStepNum" + i,
    });
    s.addText(st.text, {
      x: rx + 0.62, y: y + 0.0, w: rw - 0.7, h: 0.8,
      fontFace: FONT_B, fontSize: 13, color: C.text1, align: "left", valign: "middle",
      margin: 0, lineSpacingMultiple: 1.15, isTextBox: true, objectName: "proofStepText" + i,
    });
  });

  // key takeaway chip
  s.addShape(pres.ShapeType.chevron, {
    x: rx, y: CONTENT_BOTTOM - 0.65, w: 0.5, h: 0.55,
    fill: { color: C.accent3 }, line: { color: C.accent3, width: 0 },
    objectName: "takeawayChevron",
  });
  s.addText("结论：XOR 对感知机这种单个线性阈值单元是线性不可分的。", {
    x: rx + 0.65, y: CONTENT_BOTTOM - 0.65, w: rw - 0.7, h: 0.55,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.accent2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "takeawayText",
  });

  setNotes(s, [
    "【约 2 分钟，本课核心】",
    "感知机的规则是：输入加权求和，加上偏置 b，若 w₁x₁+w₂x₂+b ≥ 0 就输出 1，否则输出 0。",
    "它划分类别的边界是一条直线：w₁x₁+w₂x₂+b=0。所以它只能实现“线性可分”的问题。",
    "反证法：假设这条直线能分开两类。正例 01 与 10 必须都严格在直线正侧，负例 00 与 11 必须都严格在负侧。",
    "看两个同类线段：00–11 与 01–10，它们的中点都是 (0.5, 0.5)。",
    "f 是仿射函数，一段线段上，f 在中点处的值等于两端点值的平均。",
    "于是中点的得分同时被要求“非负”（来自正例）和“严格为负”（来自负例），这是矛盾。",
    "所以不存在能分开这四个点的直线，单层感知机不可能实现 XOR。",
    "这个结论很重要：它是历史上第一波神经网络被质疑的原因，也直接指向下一张要讲的解法——加入非线性隐藏层。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 6 — Two-layer network that solves XOR
// ---------------------------------------------------------------------------
function slide6() {
  const s = contentSlide("两层网络：两个隐藏单元 + 一个输出单元", undefined);

  // ---- Network diagram on left ----
  const nx = 0.55, ny = 1.5, nw = 6.1, nh = 4.95;
  s.addShape(pres.ShapeType.rect, {
    x: nx, y: ny, w: nw, h: nh,
    fill: { color: C.background2 },
    line: { color: C.dk2, width: 1 },
    objectName: "netBg",
  });

  // layer x positions
  const inX = nx + 1.0;
  const hidX = nx + 3.1;
  const outX = nx + 5.2;

  const inY1 = ny + 1.5, inY2 = ny + 2.5;
  const hidY1 = ny + 1.2, hidY2 = ny + 3.0;
  const outY = ny + 2.2;

  // connection lines (drawn first so nodes sit on top)
  const drawEdge = (x1, y1, x2, y2, name, color) => {
    const dx = x2 - x1, dy = y2 - y1;
    s.addShape(pres.ShapeType.line, {
      x: x1, y: y1, w: dx, h: dy,
      line: { color: color || C.dk2, width: 1.5 },
      objectName: name,
    });
  };
  drawEdge(inX, inY1, hidX, hidY1, "edge11", C.accent1);
  drawEdge(inX, inY1, hidX, hidY2, "edge12", C.accent1);
  drawEdge(inX, inY2, hidX, hidY1, "edge21", C.accent1);
  drawEdge(inX, inY2, hidX, hidY2, "edge22", C.accent1);
  drawEdge(hidX, hidY1, outX, outY, "edge_h1", C.accent2);
  drawEdge(hidX, hidY2, outX, outY, "edge_h2", C.accent2);

  // arrowheads: small triangles on the output edge
  const head = (x, y, name, color) => {
    s.addShape(pres.ShapeType.triangle, {
      x: x - 0.08, y: y - 0.10, w: 0.16, h: 0.20,
      fill: { color: color }, line: { color: color, width: 0 }, rotate: 90,
      objectName: name,
    });
  };
  head(hidX + (outX - hidX) * 0.5, hidY1 + (outY - hidY1) * 0.5, "headH1", C.accent2);
  head(hidX + (outX - hidX) * 0.5, hidY2 + (outY - hidY2) * 0.5, "headH2", C.accent2);

  // input nodes
  const node = (cx, cy, label, name, fill, sub) => {
    s.addShape(pres.ShapeType.roundRect, {
      x: cx - 0.35, y: cy - 0.35, w: 0.7, h: 0.7, rectRadius: 0.14,
      fill: { color: fill },
      line: { color: C.background1, width: 1.5 },
      objectName: name,
    });
    s.addText(label, {
      x: cx - 0.35, y: cy - 0.35, w: 0.7, h: 0.7,
      fontFace: FONT_H, fontSize: 15, bold: true, color: C.background1,
      align: "center", valign: "middle", margin: 0, isTextBox: true,
      objectName: name + "Label",
    });
    if (sub) {
      s.addText(sub, {
        x: cx - 0.5, y: cy + 0.42, w: 1.0, h: 0.28,
        fontFace: FONT_B, fontSize: 10, color: C.text2, align: "center", valign: "middle",
        margin: 0, isTextBox: true, objectName: name + "Sub",
      });
    }
  };
  node(inX, inY1, "x₁", "inNode1", C.accent1);
  node(inX, inY2, "x₂", "inNode2", C.accent1);
  node(hidX, hidY1, "h₁", "h1Node", C.accent3, "s = x₁+x₂");
  node(hidX, hidY2, "h₂", "h2Node", C.accent3, "s = x₁+x₂");
  node(outX, outY, "y", "outNode", C.accent2);

  // layer captions
  s.addText("输入层", {
    x: inX - 0.6, y: ny + 0.35, w: 1.2, h: 0.3,
    fontFace: FONT_B, fontSize: 11, bold: true, color: C.text2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "layerIn",
  });
  s.addText("隐藏层（非线性）", {
    x: hidX - 0.9, y: ny + 0.35, w: 1.8, h: 0.3,
    fontFace: FONT_B, fontSize: 11, bold: true, color: C.accent3, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "layerHid",
  });
  s.addText("输出层", {
    x: outX - 0.6, y: ny + 0.35, w: 1.2, h: 0.3,
    fontFace: FONT_B, fontSize: 11, bold: true, color: C.accent2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "layerOut",
  });

  // output formula on bottom of diagram
  s.addText("y ∈ {0,1}；h₁,h₂ ∈ {0,1}", {
    x: nx + 0.2, y: ny + nh - 0.55, w: nw - 0.4, h: 0.35,
    fontFace: FONT_B, fontSize: 12, italic: true, color: C.text2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "netFormula",
  });

  // ---- Right: rule cards ----
  const rx = 6.95, rw = W - M - rx;

  const card = (y, h, title, body, color) => {
    s.addShape(pres.ShapeType.roundRect, {
      x: rx, y: y, w: rw, h: h, rectRadius: 0.10,
      fill: { color: color, transparency: 8 },
      line: { color: color, width: 1 },
      objectName: "netCard" + title,
    });
    s.addText(title, {
      x: rx + 0.2, y: y + 0.12, w: rw - 0.4, h: 0.35,
      fontFace: FONT_H, fontSize: 14, bold: true, color: color,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
      objectName: "netCardTitle" + title,
    });
    s.addText(body, {
      x: rx + 0.2, y: y + 0.5, w: rw - 0.4, h: h - 0.6,
      fontFace: FONT_B, fontSize: 13, color: C.text1,
      align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.25,
      isTextBox: true, objectName: "netCardBody" + title,
    });
  };

  card(CONTENT_TOP, 1.2,
    "① 公共求和：s = x₁ + x₂",
    "两个隐藏单元都先计算同一个中间量 s ∈ {0,1,2}。",
    C.accent1);

  card(CONTENT_TOP + 1.35, 1.55,
    "② 两个阈值单元",
    "h₁ = 1 当 s ≥ 1，否则 0；\nh₂ = 1 当 s ≥ 2，否则 0。\n注意：它们对 s 的阈值不同，是一个非线性“折角”。",
    C.accent3);

  card(CONTENT_TOP + 3.05, 1.4,
    "③ 输出单元：y = 1 当 h₁ − h₂ ≥ 1",
    "h₁ − h₂ 只有在 h₁=1 且 h₂=0 时等于 1，\n对应 s 恰为 1 —— 也就是两输入恰好一开一关。",
    C.accent2);

  s.addText("功能块可以整体移动：s 与两个比较器一起，构成“最多开一个”的检测器。", {
    x: rx, y: CONTENT_TOP + 4.55, w: rw, h: 0.35,
    fontFace: FONT_B, fontSize: 12, italic: true, color: C.text2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "netFootnote",
  });

  setNotes(s, [
    "【约 2 分钟】",
    "解决办法：在输入与输出之间加一层隐藏单元，引入非线性。",
    "两个隐藏单元先共享同一个求和量 s = x₁ + x₂，s 的取值是 0、1、2。",
    "h₁ 在 s ≥ 1 时输出 1 —— 也就是“是否至少有一个开关打开”。",
    "h₂ 在 s ≥ 2 时输出 1 —— 也就是“是否两个都打开”。",
    "输出单元看 h₁ − h₂：只有 h₁ 为 1 且 h₂ 为 0（即 s 恰好等于 1）时，这个差才等于 1。",
    "所以 y 在“恰好一个输入打开”时为 1，正是 XOR。",
    "关键在于隐藏单元里“≥ 1”和“≥ 2”的不同阈值，它们制造了一个折点，打破了原来的单一线性边界。",
    "从结构视角看，这一组（求和 + 两个比较器）是一个可以整体搬动的功能块。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 7 — Feature space (h1,h2)
// ---------------------------------------------------------------------------
function slide7() {
  const s = contentSlide("换成 (h₁, h₂) 特征平面：两点重合，一条线就够了", undefined);

  // ---- Left: original plane ----
  const LX = 0.55, LY = 1.5, LW = 5.7, LH = 4.9;
  s.addShape(pres.ShapeType.rect, {
    x: LX, y: LY, w: LW, h: LH,
    fill: { color: C.background2 }, line: { color: C.dk2, width: 1 },
    objectName: "origPlaneBg",
  });
  s.addText("原平面 (x₁, x₂)", {
    x: LX + 0.15, y: LY + 0.12, w: 3.0, h: 0.3,
    fontFace: FONT_H, fontSize: 13, bold: true, color: C.text1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "origPlaneTitle",
  });

  const oPadL = 0.65, oPadB = 0.55, oPadT = 0.5, oPadR = 0.3;
  const oOx = LX + oPadL, oOy = LY + LH - oPadB;
  const oUx = LW - oPadL - oPadR, oUy = LH - oPadT - oPadB;
  const oX = (v) => oOx + v * oUx, oY = (v) => oOy - v * oUy;

  s.addShape(pres.ShapeType.line, { x: oOx, y: oOy, w: oUx, h: 0, line: { color: C.text1, width: 1.2 }, objectName: "origXaxis" });
  s.addShape(pres.ShapeType.line, { x: oOx, y: oOy, w: 0, h: -oUy, line: { color: C.text1, width: 1.2 }, objectName: "origYaxis" });

  // dashed diagonal + the "no line" indication as empty marker
  s.addShape(pres.ShapeType.line, {
    x: oX(0), y: oY(0), w: oX(1) - oX(0), h: oY(1) - oY(0),
    line: { color: C.text2, width: 1.25, dashType: "dash" },
    objectName: "origDiag",
  });
  s.addText("无直线可分", {
    x: oX(0.5) - 0.65, y: oY(0.5) + 0.35, w: 1.3, h: 0.3,
    fontFace: FONT_B, fontSize: 11, italic: true, color: C.accent2, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "origNoLine",
  });

  const origPts = [
    { x: 0, y: 0, cls: 0, lbl: "00", lt: false },
    { x: 1, y: 0, cls: 1, lbl: "10", lt: true },
    { x: 0, y: 1, cls: 1, lbl: "01", lt: false },
    { x: 1, y: 1, cls: 0, lbl: "11", lt: true },
  ];
  origPts.forEach((p, i) => {
    const cx = oX(p.x), cy = oY(p.y), r = 0.14;
    if (p.cls === 1) {
      s.addShape(pres.ShapeType.rect, {
        x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
        fill: { color: C.accent2 }, line: { color: C.background1, width: 1.5 },
        objectName: "origMark" + i,
      });
    } else {
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
        fill: { color: C.accent1 }, line: { color: C.background1, width: 1.5 },
        objectName: "origMark" + i,
      });
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - 0.045, y: cy - 0.045, w: 0.09, h: 0.09,
        fill: { color: C.background2 }, line: { color: C.background2, width: 0 },
        objectName: "origMarkHole" + i,
      });
    }
    const lx = p.lt ? cx + 0.2 : cx - 0.55;
    const ly = p.lt ? cy + 0.05 : cy + 0.18;
    s.addText(p.lbl, {
      x: lx, y: ly, w: 0.5, h: 0.28,
      fontFace: FONT_B, fontSize: 11, bold: true, color: C.text1,
      align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "origLbl" + i,
    });
  });

  // mapping arrow in the middle
  s.addShape(pres.ShapeType.rightArrow, {
    x: LX + LW + 0.15, y: LY + LH / 2 - 0.2, w: 0.55, h: 0.4,
    fill: { color: C.accent3 }, line: { color: C.accent3, width: 0 },
    objectName: "mapArrow",
  });
  s.addText("映射", {
    x: LX + LW + 0.1, y: LY + LH / 2 - 0.6, w: 0.65, h: 0.28,
    fontFace: FONT_B, fontSize: 10, bold: true, color: C.accent3, align: "center", valign: "middle",
    margin: 0, isTextBox: true, objectName: "mapArrowLabel",
  });

  // ---- Right: h1-h2 feature plane ----
  const RX = 7.05, RY = 1.5, RW = 5.55, RH = 4.9;
  s.addShape(pres.ShapeType.rect, {
    x: RX, y: RY, w: RW, h: RH,
    fill: { color: C.background2 }, line: { color: C.dk2, width: 1 },
    objectName: "featPlaneBg",
  });
  s.addText("特征平面 (h₁, h₂)，h₁, h₂ ∈ {0, 1}", {
    x: RX + 0.15, y: RY + 0.12, w: 4.6, h: 0.3,
    fontFace: FONT_H, fontSize: 13, bold: true, color: C.text1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "featPlaneTitle",
  });

  const fPadL = 0.8, fPadB = 0.7, fPadT = 0.6, fPadR = 0.55;
  const fOx = RX + fPadL, fOy = RY + RH - fPadB;
  const fUx = RW - fPadL - fPadR, fUy = RH - fPadT - fPadB;
  const fX = (v) => fOx + v * fUx, fY = (v) => fOy - v * fUy;

  s.addShape(pres.ShapeType.line, { x: fOx, y: fOy, w: fUx, h: 0, line: { color: C.text1, width: 1.2 }, objectName: "featXaxis" });
  s.addShape(pres.ShapeType.line, { x: fOx, y: fOy, w: 0, h: -fUy, line: { color: C.text1, width: 1.2 }, objectName: "featYaxis" });
  s.addText("h₁", {
    x: fOx + fUx + 0.02, y: fOy - 0.2, w: 0.45, h: 0.3,
    fontFace: FONT_B, fontSize: 12, bold: true, color: C.text1, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "featXlabel",
  });
  s.addText("h₂", {
    x: fOx - 0.55, y: fOy - fUy - 0.35, w: 0.45, h: 0.3,
    fontFace: FONT_B, fontSize: 12, bold: true, color: C.text1, align: "right", valign: "middle",
    margin: 0, isTextBox: true, objectName: "featYlabel",
  });
  [0, 1].forEach((v, i) => {
    s.addText(String(v), {
      x: fX(v) - 0.2, y: fOy + 0.1, w: 0.4, h: 0.28,
      fontFace: FONT_B, fontSize: 11, color: C.text2, align: "center", valign: "middle",
      margin: 0, isTextBox: true, objectName: "featXTick" + i,
    });
    s.addText(String(v), {
      x: fOx - 0.55, y: fY(v) - 0.14, w: 0.4, h: 0.28,
      fontFace: FONT_B, fontSize: 11, color: C.text2, align: "right", valign: "middle",
      margin: 0, isTextBox: true, objectName: "featYTick" + i,
    });
  });

  // decision boundary: h1 - h2 >= 1  -> the segment from (1,0)
  // line h1 - h2 = 0.5 is the boundary; shade region
  // Draw the region h1-h2>0 (triangle) as a soft highlighted shape:
  // polygon (0.5,0) (1,0) (1,0.5)  — need freeform; approximate with triangle
  s.addShape(pres.ShapeType.triangle, {
    x: fX(0.5), y: fY(0.5), w: fX(1) - fX(0.5), h: fY(0) - fY(0.5),
    fill: { color: C.accent2, transparency: 80 },
    line: { color: C.accent2, width: 1, transparency: 30 },
    rotate: 0,
    objectName: "featRegion",
  });
  // boundary line: h1 - h2 = 0.5
  s.addShape(pres.ShapeType.line, {
    x: fX(0.5), y: fY(0), w: fX(1) - fX(0.5), h: fY(0.5) - fY(0),
    line: { color: C.accent2, width: 2.5 },
    objectName: "featBoundary",
  });
  s.addText("y = 1 区域", {
    x: fX(0.8), y: fY(0.15) + 0.1, w: 1.0, h: 0.3,
    fontFace: FONT_B, fontSize: 11, bold: true, color: C.accent2,
    align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "featRegionLabel",
  });

  // Points in feature plane
  // 00 -> (0,0)  class 0
  // 01 -> (1,0)  class 1
  // 10 -> (1,0)  class 1 (overlaps)
  // 11 -> (1,1)  class 0
  const fpt = (x, y, cls, name, offsetX, offsetY, lbl) => {
    const cx = fX(x), cy = fY(y), r = 0.15;
    if (cls === 1) {
      s.addShape(pres.ShapeType.rect, {
        x: cx - r + (offsetX || 0), y: cy - r + (offsetY || 0), w: 2 * r, h: 2 * r,
        fill: { color: C.accent2 }, line: { color: C.background1, width: 1.5 },
        objectName: name,
      });
    } else {
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - r + (offsetX || 0), y: cy - r + (offsetY || 0), w: 2 * r, h: 2 * r,
        fill: { color: C.accent1 }, line: { color: C.background1, width: 1.5 },
        objectName: name,
      });
      s.addShape(pres.ShapeType.ellipse, {
        x: cx - 0.05 + (offsetX || 0), y: cy - 0.05 + (offsetY || 0), w: 0.1, h: 0.1,
        fill: { color: C.background2 }, line: { color: C.background2, width: 0 },
        objectName: name + "Hole",
      });
    }
    if (lbl) {
      s.addText(lbl, {
        x: cx + 0.22 + (offsetX || 0), y: cy - 0.16 + (offsetY || 0), w: 1.3, h: 0.3,
        fontFace: FONT_B, fontSize: 11, bold: true, color: C.text1,
        align: "left", valign: "middle", margin: 0, isTextBox: true,
        objectName: name + "Lbl",
      });
    }
  };
  fpt(0, 0, 0, "featPt00", 0, 0, "00");
  // two positive points with slight offset to show they coincide
  fpt(1, 0, 1, "featPtA", -0.09, 0.09, "01 ≡ 10");
  fpt(1, 0, 1, "featPtB", 0.09, -0.09, "");
  fpt(1, 1, 0, "featPt11", 0, 0, "11");

  // reading note under the plane
  s.addText("两个正例在特征平面上重合为一点：01、10 → (1,0)", {
    x: RX + 0.15, y: RY + RH - 0.55, w: RW - 0.3, h: 0.4,
    fontFace: FONT_B, fontSize: 11, italic: true, color: C.accent2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "featReading",
  });

  // small legend for tracking
  s.addText("追踪：00→(0,0) ｜ 01→(1,0) ｜ 10→(1,0) ｜ 11→(1,1)", {
    x: LX, y: LY + LH + 0.08, w: LW + 2.5, h: 0.32,
    fontFace: FONT_B, fontSize: 11, color: C.text2, align: "left", valign: "middle",
    margin: 0, isTextBox: true, objectName: "trackLegend",
  });

  setNotes(s, [
    "【约 1.5 分钟】",
    "把两个隐藏单元的输出 h₁、h₂ 当作新坐标，画在右侧的特征平面上。",
    "映射关系：00→(0,0)；01→(1,0)；10→(1,0)；11→(1,1)。",
    "注意：01 和 10 这两个正例在特征平面上重合为一个点 (1,0)。",
    "在特征平面上，y 的判定是 h₁ − h₂ ≥ 1，等价于画一条 h₁ − h₂ = 0.5 的直线。",
    "这条线把 (1,0) 单独划到一侧，其余两点 (0,0)、(1,1) 在另一侧 —— 干净地分开了。",
    "这就是关键：原平面上线性不可分，换到新特征表示后变成线性可分。",
    "隐藏层的作用不只是“多加一层”，而是把输入重新表示为对新任务友好的特征。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 8 — Accuracy comparison (native chart)
// ---------------------------------------------------------------------------
function slide8() {
  const s = contentSlide("四个样本上的正确率：从 50% 到 100%", undefined);

  s.addText("规则固定、样本只有四个，这是演示，不代表训练或泛化结果。", {
    x: M, y: CONTENT_TOP, w: W - 2 * M, h: 0.35,
    fontFace: FONT_B, fontSize: 12, italic: true, color: C.text2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "chartDisclaimer",
  });

  const labels = ["恒预测 0", "单层感知机（OR 规则）", "两层网络"];
  const data = [
    {
      name: "正确率（%）",
      labels: labels,
      values: [50, 75, 100],
    },
  ];

  s.addChart(pres.charts.BAR, data, {
    x: 0.9, y: CONTENT_TOP + 0.55, w: 7.4, h: 4.4,
    barDir: "col",
    barGapWidthPct: 45,
    showTitle: true,
    title: "在 XOR 四样本上的正确率",
    titleFontFace: FONT_H,
    titleFontSize: 14,
    titleColor: C.text1,
    showValue: true,
    dataLabelPosition: "outEnd",
    dataLabelColor: C.text1,
    dataLabelFontFace: FONT_B,
    dataLabelFontSize: 12,
    chartColors: [C.accent1],
    catAxisLabelColor: C.text2,
    catAxisLabelFontFace: FONT_B,
    catAxisLabelFontSize: 11,
    valAxisLabelColor: C.text2,
    valAxisLabelFontFace: FONT_B,
    valAxisLabelFontSize: 10,
    valGridLine: { color: "EEF2F7", size: 0.75 },
    catGridLine: { style: "none" },
    showLegend: false,
    valAxisMaxVal: 110,
    valAxisMinVal: 0,
    valAxisMajorUnit: 25,
    valAxisTitle: "",
    objectName: "accuracyChart",
  });

  // Right side: reading notes as grouped cards + small math
  const rx = 8.5, rw = W - M - rx;
  s.addText("读图：正确率不是越高越\u201c可信\u201d", {
    x: rx, y: CONTENT_TOP + 0.35, w: rw, h: 0.35,
    fontFace: FONT_H, fontSize: 15, bold: true, color: C.accent1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "chartReadHead",
  });

  const accRows = [
    { lbl: "恒预测 0", val: "2 / 4 = 50%", note: "00、11 猜对，01、10 猜错" },
    { lbl: "单层感知机（OR 规则）", val: "3 / 4 = 75%", note: "00 判对，其余三个猜对两个" },
    { lbl: "两层网络", val: "4 / 4 = 100%", note: "四个样本全部判对" },
  ];
  accRows.forEach((r, i) => {
    const y = CONTENT_TOP + 0.85 + i * 1.25;
    s.addShape(pres.ShapeType.roundRect, {
      x: rx, y: y, w: rw, h: 1.05, rectRadius: 0.10,
      fill: { color: i === 2 ? C.accent2 : i === 1 ? C.accent1 : C.dk2, transparency: 88 },
      line: { color: i === 2 ? C.accent2 : i === 1 ? C.accent1 : C.dk2, width: 1 },
      objectName: "accCard" + i,
    });
    s.addText(r.lbl, {
      x: rx + 0.18, y: y + 0.08, w: rw - 0.36, h: 0.35,
      fontFace: FONT_B, fontSize: 12, bold: true,
      color: i === 2 ? C.accent2 : i === 1 ? C.accent1 : C.text1,
      align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "accCardLbl" + i,
    });
    s.addText(r.val, {
      x: rx + 0.18, y: y + 0.42, w: rw - 0.36, h: 0.35,
      fontFace: FONT_H, fontSize: 15, bold: true, color: C.text1,
      align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "accCardVal" + i,
    });
    s.addText(r.note, {
      x: rx + 0.18, y: y + 0.72, w: rw - 0.36, h: 0.28,
      fontFace: FONT_B, fontSize: 10, italic: true, color: C.text2,
      align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "accCardNote" + i,
    });
  });

  s.addShape(pres.ShapeType.chevron, {
    x: rx, y: CONTENT_BOTTOM - 0.55, w: 0.45, h: 0.5,
    fill: { color: C.accent3 }, line: { color: C.accent3, width: 0 },
    objectName: "chartNoteChevron",
  });
  s.addText("结论只在本题假设下成立：正确率由“规则与数据是否匹配”决定。", {
    x: rx + 0.55, y: CONTENT_BOTTOM - 0.55, w: rw - 0.6, h: 0.5,
    fontFace: FONT_B, fontSize: 11, bold: true, color: C.accent2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "chartNoteText",
  });

  setNotes(s, [
    "【约 1 分钟】",
    "四条样本上比较三个规则的正确率。",
    "恒预测 0：四个样本里只有 00 和 11 判对，2/4 = 50%。",
    "以 OR 为规则的单层感知机：只要有一个输入为 1 就输出 1，因此 00 判为 0（对），01、10、11 判为 1，其中 01、10 对，11 错，3/4 = 75%。",
    "刚才的两层网络：四个样本全部判对，4/4 = 100%。",
    "重要提醒：这是“指定规则 + 四个固定样本”的演示，不是训练得到的准确率，也不能外推到其他数据或泛化性能。",
    "它说明的是：单层线性阈值的表达上限恰好卡在这类任务上，而加入非线性隐藏层可以跨过去。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 9 — Exercise
// ---------------------------------------------------------------------------
function slide9() {
  const s = contentSlide("课堂小练：把输出条件改成 h₁ + h₂ ≥ 1", undefined);

  // question card
  s.addShape(pres.ShapeType.roundRect, {
    x: M, y: CONTENT_TOP, w: W - 2 * M, h: 1.15, rectRadius: 0.10,
    fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 },
    objectName: "exQuestionBox",
  });
  s.addText("若把输出单元的判定改为  h₁ + h₂ ≥ 1，哪个输入的预测会改变？", {
    x: M + 0.3, y: CONTENT_TOP, w: W - 2 * M - 0.6, h: 1.15,
    fontFace: FONT_H, fontSize: 22, bold: true, color: C.background1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "exQuestion",
  });

  // left: h_1, h_2 table (editable native table)
  s.addText("先填写这张隐藏层输出表：", {
    x: M, y: CONTENT_TOP + 1.4, w: 6.0, h: 0.35,
    fontFace: FONT_B, fontSize: 13, bold: true, color: C.text2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "exTableHead",
  });

  const rows = [
    [{ text: "输入", options: { bold: true } },
     { text: "s", options: { bold: true } },
     { text: "h₁", options: { bold: true } },
     { text: "h₂", options: { bold: true } },
     { text: "预测", options: { bold: true } }],
    [{ text: "00" }, { text: "0" }, { text: "0" }, { text: "0" }, { text: "0" }],
    [{ text: "01" }, { text: "1" }, { text: "1" }, { text: "0" }, { text: "1" }],
    [{ text: "10" }, { text: "1" }, { text: "1" }, { text: "0" }, { text: "1" }],
    [{ text: "11" }, { text: "2" }, { text: "1" }, { text: "1" }, { text: "?" }],
  ];
  s.addTable(rows, {
    x: M, y: CONTENT_TOP + 1.85, w: 6.0,
    colW: [1.2, 1.0, 1.0, 1.0, 1.8],
    rowH: 0.65,
    border: { type: "solid", pt: 1, color: C.dk2 },
    fill: { color: C.background1 },
    fontFace: FONT_B, fontSize: 16, color: C.text1,
    align: "center", valign: "middle",
    objectName: "exHideTable",
  });

  // highlight row 11 with chevron
  s.addShape(pres.ShapeType.chevron, {
    x: M - 0.5, y: CONTENT_TOP + 1.85 + 4 * 0.65 + 0.08, w: 0.38, h: 0.48,
    fill: { color: C.accent2 }, line: { color: C.accent2, width: 0 },
    objectName: "exRowMark",
  });

  // right: editable scratch area for the student's reasoning
  const rx = 7.0, rw = W - M - rx;
  s.addShape(pres.ShapeType.rect, {
    x: rx, y: CONTENT_TOP + 1.4, w: rw, h: 4.05,
    fill: { color: C.background2, transparency: 0 },
    line: { color: C.dk2, width: 1.25, dashType: "dash" },
    objectName: "exScratchArea",
  });
  s.addText("在这里写下你的推理：", {
    x: rx + 0.25, y: CONTENT_TOP + 1.55, w: rw - 0.5, h: 0.35,
    fontFace: FONT_H, fontSize: 14, bold: true, color: C.text2,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "exScratchHead",
  });
  s.addText([
    { text: "1. 写出 11 的 h₁、h₂。", options: {} },
    { text: "\n2. 计算 h₁ + h₂，对照阈值。", options: {} },
    { text: "\n3. 比较新旧两个预测。", options: {} },
    { text: "\n4. 其余三个输入是否改变？", options: {} },
  ], {
    x: rx + 0.25, y: CONTENT_TOP + 2.0, w: rw - 0.5, h: 1.85,
    fontFace: FONT_B, fontSize: 13, color: C.text2, align: "left", valign: "top",
    margin: 0, lineSpacingMultiple: 1.25, isTextBox: true, objectName: "exScratchPrompts",
  });

  // answer hidden: put in notes only. No answer on slide.

  setNotes(s, [
    "【约 1 分钟练习 + 讲解】",
    "问题：若把输出单元判定改为 h₁ + h₂ ≥ 1，哪个输入的预测会改变？（答案与推导只在备注里。）",
    "推导：",
    "• 00：s=0，h₁=0，h₂=0，h₁+h₂=0 < 1，预测 0（不变）。",
    "• 01：s=1，h₁=1，h₂=0，h₁+h₂=1 ≥ 1，预测 1（不变）。",
    "• 10：同 01，预测 1（不变）。",
    "• 11：s=2，h₁=1，h₂=1，h₁+h₂=2 ≥ 1，预测 1 —— 原来 h₁−h₂=0 输出 0，现在改为 1。",
    "答案：只有输入 11 的预测改变，从 0 变为 1。",
    "改写后的整体行为：只要 s ≥ 1 就输出 1，即“至少一个输入为 1” —— 这正是 OR。",
    "可见，同一组隐藏表示通过改变输出规则就能实现不同函数；结构决定表示，读出头决定“问题怎么被问出来”。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Slide 10 — Wrap-up
// ---------------------------------------------------------------------------
function slide10() {
  const s = pres.addSlide({ masterName: "sectionDark" });

  s.addText("回到开头的问题", {
    x: M + 0.05, y: 0.55, w: 8, h: 0.4,
    fontFace: FONT_B, fontSize: 13, color: C.lt2, charSpacing: 1,
    align: "left", valign: "middle", margin: 0, isTextBox: true, objectName: "wrapKicker",
  });

  s.addText("一个“判断总分是否达标”的单元，\n为什么解决不了异或？", {
    x: M + 0.05, y: 1.05, w: 9.6, h: 1.55,
    fontFace: FONT_H, fontSize: 32, bold: true, color: C.background1,
    align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.15,
    isTextBox: true, objectName: "wrapTitle",
  });

  // three takeaway cards
  const cards = [
    {
      title: "① 线性阈值的极限",
      body: "单个感知机只能画一条直线。XOR 的两类中点重合于 (0.5, 0.5)，要求该点同时非负和严格负 —— 矛盾。",
      color: C.accent2,
    },
    {
      title: "② 非线性隐藏层的作用",
      body: "两个不同阈值的隐藏单元把输入重表示为 (h₁, h₂)，正例在特征平面重合，换到新空间后便线性可分。",
      color: C.accent3,
    },
    {
      title: "③ 迁移到“两输入是否相同”",
      body: "XOR 检测“不同”。判断“相同”只需交换两类输出，或改用 h₁ + h₂ ≥ 1 —— 结构与本题一致，改动在读出层。",
      color: C.accent1,
    },
  ];
  const cy0 = 3.05;
  const cw = (W - 2 * M - 2 * 0.3) / 3;
  const ch = 3.15;
  cards.forEach((c, i) => {
    const cx = M + i * (cw + 0.3);
    s.addShape(pres.ShapeType.roundRect, {
      x: cx, y: cy0, w: cw, h: ch, rectRadius: 0.12,
      fill: { color: C.dk2 },
      line: { color: c.color, width: 1.5 },
      objectName: "wrapCard" + i,
    });
    s.addShape(pres.ShapeType.rect, {
      x: cx + 0.22, y: cy0 + 0.28, w: 0.5, h: 0.5,
      fill: { color: c.color }, line: { color: c.color, width: 0 },
      objectName: "wrapCardBadge" + i,
    });
    s.addText(c.title, {
      x: cx + 0.85, y: cy0 + 0.22, w: cw - 1.0, h: 0.6,
      fontFace: FONT_H, fontSize: 15, bold: true, color: C.background1,
      align: "left", valign: "middle", margin: 0, isTextBox: true,
      objectName: "wrapCardTitle" + i,
    });
    s.addText(c.body, {
      x: cx + 0.22, y: cy0 + 0.95, w: cw - 0.44, h: ch - 1.15,
      fontFace: FONT_B, fontSize: 12.5, color: C.lt2,
      align: "left", valign: "top", margin: 0, lineSpacingMultiple: 1.35,
      isTextBox: true, objectName: "wrapCardBody" + i,
    });
  });

  setNotes(s, [
    "【约 1 分钟总结】",
    "回到开场：一盏灯由两个独立开关控制，“恰有一个打开时亮”。",
    "这就是异或。它把我们引向三件事。",
    "第一，单个线性阈值单元只能划出一条直线，面对 XOR 的四点线性不可分；中点论证给出严格的反证。",
    "第二，引入非线性隐藏层后，输入被重表示为 (h₁, h₂)，原本重合的正例在新平面成为可分的一点，一条线就够了。",
    "第三，这个结构可以迁移：判断“两个输入是否相同”只需调整读出头（例如交换两类输出或改用 h₁+h₂≥1），隐藏表示不变。",
    "留一个课后思考：如果允许多个隐藏单元、更多层，能否表示任意布尔函数？这正是多层网络与通用近似问题的起点。",
  ].join("\n"));
}

// ---------------------------------------------------------------------------
// Build
// ---------------------------------------------------------------------------
async function main() {
  registerLayouts();
  slide1();
  slide2();
  slide3();
  slide4();
  slide5();
  slide6();
  slide7();
  slide8();
  slide9();
  slide10();

  await pres.writeFile({ fileName: "deck.pptx" });
  await applyTheme("deck.pptx", THEME);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
