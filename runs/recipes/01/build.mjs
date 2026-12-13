// deck.pptx — 感知机为什么解决不了异或问题（10页，16:9，可编辑）
// 运行：node build_xor.mjs  —— 依赖 pptxgenjs 4.x、./lib/cjk-text.js
// 字体：Noto Sans CJK SC（环境已装）。所有视觉元素由 PptxGenJS 原生生成，无图片/栅格。
import pptxgen from "pptxgenjs";
import { fitsBox } from "./lib/cjk-text.js";

const SW = 10, SH = 5.625;
const F_HEAD = "Noto Sans CJK SC", F_BODY = "Noto Sans CJK SC", F_MONO = "Consolas";

// ── 调色板：冷静教学风，深底 + 明亮强调 ──────────────────────────
const C = {
  bg: "F4F6FA", bgDeep: "15213A", card: "FFFFFF", cardDeep: "1E2D4A",
  ink: "17212B", inkDeep: "E9EEF6", muted: "5B6B7C", mutedDeep: "9FB0C6",
  line: "D9E0EA", lineDeep: "2E405E",
  brand: "2457A6", brandSoft: "5B8DD6", accent: "E4572E", accentSoft: "F2A65A",
  ok: "1E8E5A", no: "C0392B", pos: "2457A6", neg: "E4572E",
};

const SHADOW = () => ({ type: "outer", color: "000000", opacity: 0.12, blur: 6, offset: 1, angle: 90 });

// ── 复用：文本按框自动校验，超宽降级 ─────────────────────────────
function fit(slide, text, opts) {
  const { x, y, w, h, fontSize, bold = false, color, align = "left", valign = "middle",
    fontFace = F_BODY, lineSpacingMultiple = 1.15, charSpacing = 0, margin = 0 } = opts;
  let pt = fontSize;
  const ladder = [fontSize, fontSize - 2, fontSize - 4, fontSize - 6, 12];
  for (const cand of ladder) {
    const r = fitsBox(text, { fontSize: cand, boxWidthIn: w - 0.05, charSpacing, bold });
    if (r.safe) { pt = cand; break; }
    pt = cand;
  }
  slide.addText(text, { x, y, w, h, fontSize: pt, bold, color, align, valign,
    fontFace, lineSpacingMultiple, charSpacing, margin });
  return pt;
}

function stripe(s, dark) {
  s.addShape(pptxgen.ShapeType.rect, { x: 0, y: 0, w: SW, h: 0.07,
    fill: { color: dark ? C.brandSoft : C.brand }, line: { width: 0 } });
  s.addShape(pptxgen.ShapeType.rect, { x: 0, y: 0.07, w: SW, h: 0.02,
    fill: { color: dark ? C.accentSoft : C.accent }, line: { width: 0 } });
}
function footer(s, n, total, dark) {
  const col = dark ? C.mutedDeep : C.muted;
  s.addText("感知机与异或问题 · 课堂讲义", { x: 0.55, y: SH - 0.34, w: 6, h: 0.24,
    fontSize: 8.5, color: col, fontFace: F_BODY, margin: 0 });
  s.addText(`${n} / ${total}`, { x: SW - 1.3, y: SH - 0.34, w: 0.75, h: 0.24,
    fontSize: 8.5, color: col, fontFace: F_BODY, align: "right", margin: 0 });
}
function header(s, kicker, title, dark) {
  s.addShape(pptxgen.ShapeType.rect, { x: 0.55, y: 0.42, w: 0.14, h: 0.14,
    fill: { color: dark ? C.accentSoft : C.accent }, line: { width: 0 } });
  s.addText(kicker, { x: 0.78, y: 0.36, w: 8.4, h: 0.26, fontSize: 11, bold: true,
    color: dark ? C.brandSoft : C.brand, fontFace: F_BODY, charSpacing: 2, margin: 0 });
  const tcol = dark ? C.inkDeep : C.ink;
  fit(s, title, { x: 0.55, y: 0.66, w: 8.9, h: 0.58, fontSize: 26, bold: true,
    color: tcol, fontFace: F_HEAD });
  s.addShape(pptxgen.ShapeType.rect, { x: 0.57, y: 1.28, w: 0.9, h: 0.04,
    fill: { color: dark ? C.brandSoft : C.brand }, line: { width: 0 } });
  s.addShape(pptxgen.ShapeType.rect, { x: 1.52, y: 1.28, w: 0.28, h: 0.04,
    fill: { color: dark ? C.accentSoft : C.accent }, line: { width: 0 } });
}
function card(s, x, y, w, h, dark, fill) {
  s.addShape(pptxgen.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.06,
    fill: { color: fill || (dark ? C.cardDeep : C.card) },
    line: { color: dark ? C.lineDeep : C.line, width: 1 }, shadow: SHADOW() });
}
function setNotes(s, text) { s.addNotes(text); }

// ── 图表原语 ─────────────────────────────────────────────────────
const SHP = pptxgen.ShapeType;
function axis(s, x, y, w, h, dark) {
  const c = dark ? C.lineDeep : C.line;
  s.addShape(SHP.line, { x, y: y + h, w, h: 0, line: { color: c, width: 1 } });
  s.addShape(SHP.line, { x, y, w: 0, h, line: { color: c, width: 1 } });
}
function pt(s, cx, cy, color, r, labelBeside, dark) {
  s.addShape(SHP.ellipse, { x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
    fill: { color }, line: { color: dark ? C.bgDeep : C.bg, width: 1.5 } });
  if (labelBeside) {
    s.addText(labelBeside.text, { x: cx + labelBeside.dx, y: cy + labelBeside.dy,
      w: 1.4, h: 0.22, fontSize: 9.5, color: labelBeside.color || (dark ? C.mutedDeep : C.muted),
      fontFace: F_BODY, align: "left", margin: 0 });
  }
}

const pres = new pptxgen();
pres.defineLayout({ name: "STD", width: SW, height: SH });
pres.layout = "STD";
pres.author = "slide-recipes";
pres.title = "感知机为什么解决不了异或问题";
const TOTAL = 10;

// ═══════════════════════════ 1. 封面 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bgDeep };
  stripe(s, true);
  s.addShape(SHP.ellipse, { x: 5.9, y: -2, w: 6.4, h: 6.4,
    fill: { color: C.brand, transparency: 84 }, line: { width: 0 } });
  s.addShape(SHP.ellipse, { x: 7.3, y: 2.8, w: 4.4, h: 4.4,
    fill: { color: C.accent, transparency: 88 }, line: { width: 0 } });
  s.addShape(SHP.roundRect, { x: 0.7, y: 0.92, w: 2.4, h: 0.4, rectRadius: 0.2,
    fill: { color: C.cardDeep }, line: { color: C.brand, width: 1 } });
  s.addText("机器学习入门 · 第一课", { x: 0.7, y: 0.92, w: 2.4, h: 0.4,
    fontSize: 10.5, bold: true, color: C.brandSoft, fontFace: F_BODY, align: "center", valign: "middle", margin: 0 });
  s.addText([{ text: "感知机为什么", options: { breakLine: true } },
    { text: "解决不了异或问题", options: {} }],
    { x: 0.68, y: 1.5, w: 8.6, h: 1.9, fontSize: 42, bold: true, color: C.inkDeep,
      fontFace: F_HEAD, lineSpacingMultiple: 1.08, margin: 0 });
  s.addShape(SHP.rect, { x: 0.72, y: 3.4, w: 2, h: 0.06, fill: { color: C.accentSoft }, line: { width: 0 } });
  s.addText("从两个开关说起：线性阈值的局限，与隐藏层的空间变换", { x: 0.7, y: 3.62, w: 8.4, h: 0.5,
    fontSize: 15, color: C.inkDeep, fontFace: F_BODY, margin: 0 });
  s.addText("课堂时长 12 分钟  ·  面向大学一年级", { x: 0.7, y: 4.6, w: 6,
    fontSize: 11.5, color: C.mutedDeep, fontFace: F_BODY, margin: 0 });
  setNotes(s, "开场：先不急着定义感知机，从一个每天都会遇到的开关场景切入，引出问题。今天这堂课要回答两个问题：（1）为什么一个简单的“分数加起来过不过阈值”的单元分不开异或；（2）为什么加一层隐藏单元就能解决。");
})();

// ═══════════════════════════ 2. 开关引入 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "开场 · 一个生活场景", "两个开关，恰有一个打开时灯亮", false);
  // 左侧：两个开关示意
  const sx = 0.6, sy = 1.7;
  card(s, sx, sy, 4.3, 2.9, false);
  s.addText("开关 A", { x: sx + 0.35, y: sy + 0.22, w: 1.6, h: 0.3, fontSize: 12, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  s.addText("开关 B", { x: sx + 2.4, y: sy + 0.22, w: 1.6, h: 0.3, fontSize: 12, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  [sx + 0.35, sx + 2.4].forEach((xr, i) => {
    s.addShape(SHP.roundRect, { x: xr, y: sy + 0.55, w: 1.6, h: 0.95, rectRadius: 0.06,
      fill: { color: i === 0 ? C.brand : C.accent }, line: { width: 0 } });
    s.addText(["0 / 1", "0 / 1"][i], { x: xr, y: sy + 0.55, w: 1.6, h: 0.95, fontSize: 20, bold: true,
      color: "FFFFFF", fontFace: F_MONO, align: "center", valign: "middle", margin: 0 });
  });
  s.addText("灯", { x: sx + 1.5, y: sy + 1.75, w: 1.2, h: 0.32, fontSize: 12, bold: true, color: C.ink, fontFace: F_HEAD, align: "center", margin: 0 });
  s.addShape(SHP.ellipse, { x: sx + 1.65, y: sy + 2.15, w: 0.6, h: 0.6,
    fill: { color: C.accentSoft }, line: { color: C.line, width: 1.5 } });
  // 右侧分析
  const rx = 5.1;
  s.addText("问题转述", { x: rx, y: 1.68, w: 4.5, h: 0.3, fontSize: 13, bold: true, color: C.brand, fontFace: F_HEAD, margin: 0 });
  const asks = [
    ["场景规则", "只有恰好一个开关打开，灯才亮。"],
    ["能否用一个单元解决？", "它得出“总分”，与阈值比较，决定是否点亮。"],
  ];
  asks.forEach((a, i) => {
    const yy = 2.08 + i * 1.25;
    card(s, rx, yy, 4.55, 1.05, false);
    s.addShape(SHP.rect, { x: rx, y: yy, w: 0.08, h: 1.05, fill: { color: i ? C.accent : C.brand }, line: { width: 0 } });
    s.addText(a[0], { x: rx + 0.25, y: yy + 0.1, w: 4.2, h: 0.32, fontSize: 12, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
    s.addText(a[1], { x: rx + 0.25, y: yy + 0.44, w: 4.2, h: 0.55, fontSize: 11, color: C.muted, fontFace: F_BODY, margin: 0 });
  });
  fit(s, "这个规则，正是异或（XOR）。", { x: rx, y: 4.55, w: 4.55, h: 0.35, fontSize: 12.5, bold: true, color: C.accent, fontFace: F_HEAD });
  footer(s, 2, TOTAL, false);
  setNotes(s, "让学生先自己判断：两个开关、一个灯泡，规则是“恰有一个打开”。直觉上它非常简单，但今天会看到：一个“分数加和 + 阈值”的单元做不了。这个规则就是异或。\n\n可以问学生：你会怎么把这个规则翻译成一个“分数”？提示：仅靠一个加法权重是做不到的。");
})();

// ═══════════════════════════ 3. 真值表 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "定义 · 异或的真值表", "两个输入只取 0 或 1：不同则 1，相同则 0", false);
  fit(s, "XOR 表示“二者是否不同”：相异输出 1，相同输出 0。", { x: 0.55, y: 1.45, w: 8.9, h: 0.36, fontSize: 12.5, color: C.muted, fontFace: F_BODY });
  // 真值表（原生控件 table）
  const hdr = (t, a) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: C.brand }, fontSize: 13, align: a, valign: "middle" } });
  const hdr2 = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: C.accent }, fontSize: 13, align: "center", valign: "middle" } });
  const body = (t, a, bold, col) => ({ text: t, options: { color: col || C.ink, fontSize: 13, align: a, valign: "middle", bold: !!bold, fontFace: F_MONO } });
  const bodyY = (t, col) => ({ text: t, options: { color: col, fontSize: 13, align: "center", valign: "middle", bold: true, fontFace: F_MONO } });
  const rows = [
    [hdr("x₁", "center"), hdr("x₂", "center"), hdr2("XOR")],
    [body("0", "center", false), body("0", "center", false), bodyY("0", C.brand)],
    [body("0", "center", false), body("1", "center", false), bodyY("1", C.accent)],
    [body("1", "center", false), body("0", "center", false), bodyY("1", C.accent)],
    [body("1", "center", false), body("1", "center", false), bodyY("0", C.brand)],
  ];
  s.addTable(rows, { x: 0.55, y: 1.95, w: 5.2, colW: [1.7, 1.7, 1.8], rowH: 0.56,
    fontFace: F_MONO, border: { type: "solid", color: C.line, pt: 1 }, fill: { color: "FFFFFF" }, margin: 0.06 });
  // 右侧解释
  const rx = 6.2;
  card(s, rx, 1.95, 3.35, 2.55, false);
  s.addText("为什么叫“异或”", { x: rx + 0.22, y: 2.08, w: 3.0, h: 0.3, fontSize: 12.5, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  s.addText([
    { text: "“异”指相异：", options: { bold: true, color: C.accent } },
    { text: " (0,1)、(1,0) 输出 1。\n", options: { color: C.muted } },
    { text: "“同”指相同：", options: { bold: true, color: C.brand } },
    { text: " (0,0)、(1,1) 输出 0。", options: { color: C.muted } },
  ], { x: rx + 0.22, y: 2.45, w: 2.95, h: 1.4, fontSize: 11.5, color: C.muted, fontFace: F_BODY, lineSpacingMultiple: 1.3, margin: 0 });
  fit(s, "回到开关：恰有一个打开 → 灯亮。", { x: rx + 0.22, y: 3.88, w: 2.95, h: 0.45, fontSize: 11, bold: true, color: C.ok, fontFace: F_BODY });
  footer(s, 3, TOTAL, false);
  setNotes(s, "逐行读表，强调四行顺序：000、011、101、110。右边用中文“异”“同”帮助记忆。提醒学生：这张表只有四行输入，所以加载到平面上就是四个点，下一页我们把它画出来。");
})();

// ═══════════════════════════ 4. 平面上的四个点 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "可视化 · 样本在平面上", "横轴 x₁、纵轴 x₂：四个输入按类别分布", false);
  // 坐标图
  const gx = 0.85, gy = 1.75, gw = 4.5, gh = 3.15;
  card(s, gx - 0.2, gy - 0.2, gw + 0.9, gh + 0.65, false);
  const px0 = gx, py0 = gy + gh;
  const scale = 0.78; // 每 1 单位对应的英寸
  const X = (v) => px0 + 0.6 + v * scale;
  const Y = (v) => py0 - 0.4 - v * scale;
  axis(s, X(0), Y(1), (gw - 0.6), gh - 0.4, false);
  // 网格刻度
  [0, 1].forEach((v) => {
    s.addText(String(v), { x: X(v) - 0.15, y: Y(0) + 0.08, w: 0.3, h: 0.2,
      fontSize: 9, color: C.muted, fontFace: F_MONO, align: "center", margin: 0 });
    s.addText(String(v), { x: X(0) - 0.4, y: Y(v) - 0.1, w: 0.28, h: 0.2,
      fontSize: 9, color: C.muted, fontFace: F_MONO, align: "right", margin: 0 });
  });
  s.addText("x₁", { x: X(1) + 0.15, y: Y(0) - 0.06, w: 0.4, h: 0.24, fontSize: 10.5, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  s.addText("x₂", { x: X(0) - 0.42, y: Y(1) - 0.34, w: 0.4, h: 0.24, fontSize: 10.5, bold: true, color: C.ink, fontFace: F_HEAD, align: "right", margin: 0 });
  // 四个点（形状 + 标签区分，不用颜色单独编码）
  const pts = [
    { x: 0, y: 0, cls: 0, label: "(0,0) · 0" },
    { x: 0, y: 1, cls: 1, label: "(0,1) · 1" },
    { x: 1, y: 0, cls: 1, label: "(1,0) · 1" },
    { x: 1, y: 1, cls: 0, label: "(1,1) · 0" },
  ];
  pts.forEach((p) => {
    const cx = X(p.x), cy = Y(p.y);
    if (p.cls === 1) {
      s.addShape(SHP.roundRect, { x: cx - 0.16, y: cy - 0.16, w: 0.32, h: 0.32, rectRadius: 0.05,
        fill: { color: C.accent }, line: { color: "FFFFFF", width: 1.5 } });
    } else {
      s.addShape(SHP.ellipse, { x: cx - 0.16, y: cy - 0.16, w: 0.32, h: 0.32,
        fill: { color: C.brand }, line: { color: "FFFFFF", width: 1.5 } });
    }
    s.addText(p.label, { x: cx + 0.2, y: cy - 0.28, w: 1.5, h: 0.24, fontSize: 9.5,
      color: C.ink, fontFace: F_BODY, align: "left", margin: 0 });
  });
  // 图例
  const lx = 5.95, ly = 1.85;
  card(s, lx, ly, 3.6, 1.1, false);
  s.addShape(SHP.ellipse, { x: lx + 0.25, y: ly + 0.2, w: 0.28, h: 0.28, fill: { color: C.brand }, line: { width: 0 } });
  s.addText("类别 0（圆点）", { x: lx + 0.62, y: ly + 0.14, w: 2.8, h: 0.3, fontSize: 11, color: C.ink, fontFace: F_BODY, margin: 0 });
  s.addShape(SHP.roundRect, { x: lx + 0.25, y: ly + 0.66, w: 0.28, h: 0.28, rectRadius: 0.04, fill: { color: C.accent }, line: { width: 0 } });
  s.addText("类别 1（方点）", { x: lx + 0.62, y: ly + 0.6, w: 2.8, h: 0.3, fontSize: 11, color: C.ink, fontFace: F_BODY, margin: 0 });
  // 说明
  const ex = 5.95, ey = 3.15;
  card(s, ex, ey, 3.6, 1.75, false);
  s.addShape(SHP.rect, { x: ex, y: ey, w: 0.08, h: 1.75, fill: { color: C.accent }, line: { width: 0 } });
  s.addText("观察", { x: ex + 0.25, y: ey + 0.14, w: 3.2, h: 0.3, fontSize: 12, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  s.addText("● 类在左下与右上，■ 类在左上与右下。", { x: ex + 0.25, y: ey + 0.5, w: 3.2, h: 0.5, fontSize: 10.5, color: C.muted, fontFace: F_BODY, lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("两组点交错分布，没有一条水平或垂直分割线。", { x: ex + 0.25, y: ey + 1.02, w: 3.2, h: 0.6, fontSize: 10.5, color: C.muted, fontFace: F_BODY, lineSpacingMultiple: 1.2, margin: 0 });
  footer(s, 4, TOTAL, false);
  setNotes(s, "强调编码方式：形状 + 文字标签，任何人（包括色觉障碍读者）都能读出类别。四个点按顺序：圆=(0,0)属于0类；方=(0,1)与(1,0)属于1类；圆=(1,1)属于0类。\n\n可以让学生自己动手：他们能在图上画出一条直线把圆点和方点分开吗？大多数会尝试一遍再失败，这正是下一张。");
})();

// ═══════════════════════════ 5. 为何直线分不开 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "论证 · 仿射得分的中点性质", "任意直线都无法把两类完全分开", false);
  // 左图：显式画多条直线，展示都失败
  const gx = 0.7, gy = 1.65, gw = 4.2, gh = 3.4;
  card(s, gx - 0.15, gy - 0.15, gw + 0.75, gh + 0.55, false);
  const px0 = gx, py0 = gy + gh - 0.3;
  const scale = 0.78;
  const X = (v) => px0 + 0.5 + v * scale;
  const Y = (v) => py0 - 0.15 - v * scale;
  // 两条不可错过的“类间线段”中点
  const mid = { x: 0.5, y: 0.5 };
  // 若干候选直线
  const SHPline = SHP.line;
  const drawLine = (x1, y1, x2, y2, dense) => s.addShape(SHPline, { x: X(x1), y: Y(y1), w: (x2 - x1) * scale, h: (y2 - y1) * scale,
    line: { color: dense ? C.accent : C.accentSoft, width: 1.8, dashType: "dash" } });
  drawLine(-0.15, 1.15, 1.15, -0.15, true);  // 反斜线，穿过中点的邻居
  drawLine(-0.1, 0.5, 1.1, 0.5, false);      // 水平
  drawLine(0.5, -0.15, 0.5, 1.15, false);    // 竖直
  // 中点标记
  s.addShape(SHP.diamond, { x: X(mid.x) - 0.13, y: Y(mid.y) - 0.13, w: 0.26, h: 0.26,
    fill: { color: C.ok }, line: { color: "FFFFFF", width: 1.5 } });
  s.addText("中点 (0.5, 0.5)", { x: X(0.5) + 0.18, y: Y(0.5) - 0.12, w: 1.4, h: 0.24,
    fontSize: 9, color: C.ok, fontFace: F_BODY, margin: 0 });
  // 点
  const pts = [
    { x: 0, y: 0, cls: 0 }, { x: 0, y: 1, cls: 1 },
    { x: 1, y: 0, cls: 1 }, { x: 1, y: 1, cls: 0 },
  ];
  pts.forEach((p) => {
    const cx = X(p.x), cy = Y(p.y);
    if (p.cls === 1) {
      s.addShape(SHP.roundRect, { x: cx - 0.13, y: cy - 0.13, w: 0.26, h: 0.26, rectRadius: 0.04,
        fill: { color: C.accent }, line: { color: "FFFFFF", width: 1 } });
    } else {
      s.addShape(SHP.ellipse, { x: cx - 0.13, y: cy - 0.13, w: 0.26, h: 0.26,
        fill: { color: C.brand }, line: { color: "FFFFFF", width: 1 } });
    }
    s.addText(`(${p.x},${p.y})`, { x: cx + 0.17, y: cy - 0.16, w: 0.9, h: 0.2, fontSize: 8, color: C.muted, fontFace: F_MONO, margin: 0 });
  });
  s.addText("无论怎样旋转，直线总会把一对同类点落到同旁", { x: gx - 0.15, y: gy + gh + 0.08, w: gw + 0.75, h: 0.28,
    fontSize: 10, bold: true, color: C.no, fontFace: F_BODY, align: "center", margin: 0 });
  // 右侧公式
  const rx = 5.3;
  card(s, rx, 1.65, 4.25, 1.05, false);
  s.addText("感知机判据", { x: rx + 0.2, y: 1.75, w: 3.8, h: 0.26, fontSize: 11, bold: true, color: C.brand, fontFace: F_HEAD, margin: 0 });
  s.addText("w₁x₁ + w₂x₂ + b ≥ 0  ⇒  输出 1", { x: rx + 0.2, y: 2.04, w: 3.9, h: 0.42, fontSize: 16, bold: true, color: C.ink, fontFace: F_MONO, valign: "middle", margin: 0 });
  card(s, rx, 2.85, 4.25, 2.1, false);
  s.addShape(SHP.rect, { x: rx, y: 2.85, w: 0.08, h: 2.1, fill: { color: C.ok }, line: { width: 0 } });
  s.addText("中点矛盾（压缩版）", { x: rx + 0.25, y: 2.95, w: 3.9, h: 0.28, fontSize: 11.5, bold: true, color: C.ok, fontFace: F_HEAD, margin: 0 });
  fit(s, "同类线段 (0,1)—(1,0) 与 (0,0)—(1,1) 的中点都是 (0.5,0.5)；", { x: rx + 0.25, y: 3.25, w: 3.9, h: 0.56, fontSize: 11, color: C.ink, fontFace: F_BODY });
  fit(s, "仿射得分在中点等于两端得分的平均。一端要求非负（输出1），另一端要求严格为负（输出0），平均不可能同时满足。", { x: rx + 0.25, y: 3.84, w: 3.9, h: 0.95, fontSize: 10.5, color: C.muted, fontFace: F_BODY });
  footer(s, 5, TOTAL, false);
  setNotes(s, "详细推导（口头，可板书）：\n记 f(x)=w₁x₁+w₂x₂+b。取 (0,1) 与 (1,0)，两者都输出 1，需 f(0,1)≥0 且 f(1,0)≥0；取 (0,0) 与 (1,1)，都输出 0，需 f(0,0)<0 且 f(1,1)<0。四个式子相加：2[f(0,0)+f(0,1)+f(1,0)+f(1,1)] = 2[2b+w₁+w₂] ... 更方便的方式是：\n中点 m=(0.5,0.5)。f(m) = w₁(0.5)+w₂(0.5)+b = ½(f(0,1)+f(1,0)) = ½(f(0,0)+f(1,1))。\n而 f(0,1),f(1,0)≥0 ⇒ f(m)≥0；f(0,0),f(1,1)<0 ⇒ f(m)<0。矛盾。这与直线是否水平、垂直、斜置无关。");
})();

// ═══════════════════════════ 6. 两层网络结构 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "构造 · 两层网络", "两个隐藏单元 + 一个输出单元", false);
  // 网络图
  const nx = 0.65, ny = 1.7, nw = 4.6, nh = 3.4;
  card(s, nx, ny, nw, nh, false);
  const r = 0.32;
  const inX = nx + 0.7, hX = nx + nw / 2, oX = nx + nw - 0.75;
  const yIn1 = ny + 1.0, yIn2 = ny + 2.3;
  const yH1 = ny + 0.9, yH2 = ny + 2.4;
  const yOut = ny + 1.65;
  const wire = (x1, y1, x2, y2) => s.addShape(SHP.line, { x: x1, y: Math.min(y1, y2), w: x2 - x1, h: Math.abs(y2 - y1),
    line: { color: C.line, width: 1.5 }, ...(y1 < y2 ? { flipV: true } : {}) });
  [[yIn1, yH1], [yIn1, yH2], [yIn2, yH1], [yIn2, yH2]].forEach(([a, b]) => wire(inX + r, a, hX - r, b));
  [[yH1, yOut], [yH2, yOut]].forEach(([a, b]) => wire(hX + r, a, oX - r, b));
  const nodeF = (cx, cy, fill, label, sub) => {
    s.addShape(SHP.ellipse, { x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
      fill: { color: fill }, line: { color: "FFFFFF", width: 1.5 }, shadow: SHADOW() });
    const runs = [{ text: label, options: { bold: true, fontSize: 10.5, color: "FFFFFF", breakLine: !!sub } }];
    if (sub) runs.push({ text: sub, options: { fontSize: 8, color: "FFFFFF" } });
    s.addText(runs, { x: cx - 0.65, y: cy - 0.32, w: 1.3, h: 0.64, align: "center", valign: "middle", fontFace: F_BODY, margin: 0 });
  };
  nodeF(inX, yIn1, C.brand, "x₁");
  nodeF(inX, yIn2, C.brand, "x₂");
  nodeF(hX, yH1, C.accent, "h₁", "s≥1");
  nodeF(hX, yH2, C.accent, "h₂", "s≥2");
  nodeF(oX, yOut, C.ok, "y", "h₁-h₂≥1");
  s.addText("输入层", { x: inX - 0.5, y: ny + nh - 0.38, w: 1.0, h: 0.22, fontSize: 9, color: C.muted, fontFace: F_BODY, align: "center", margin: 0 });
  s.addText("隐藏层", { x: hX - 0.5, y: ny + nh - 0.38, w: 1.0, h: 0.22, fontSize: 9, color: C.muted, fontFace: F_BODY, align: "center", margin: 0 });
  s.addText("输出层", { x: oX - 0.5, y: ny + nh - 0.38, w: 1.0, h: 0.22, fontSize: 9, color: C.muted, fontFace: F_BODY, align: "center", margin: 0 });
  // 各单元规则
  const rx = 5.6;
  const rules = [
    ["s = x₁ + x₂", "先求和，作为两个隐藏单元的共享输入。", C.brand],
    ["h₁ = 1 (当 s ≥ 1)", "第一个隐藏单元：和达到 1 就亮。", C.accent],
    ["h₂ = 1 (当 s ≥ 2)", "第二个隐藏单元：和达到 2 才亮。", C.accent],
    ["y = 1 (当 h₁ − h₂ ≥ 1)", "输出单元只比较两个隐藏单元。", C.ok],
  ];
  rules.forEach((rl, i) => {
    const yy = 1.68 + i * 0.82;
    card(s, rx, yy, 4.05, 0.68, false);
    s.addShape(SHP.rect, { x: rx, y: yy, w: 0.07, h: 0.68, fill: { color: rl[2] }, line: { width: 0 } });
    s.addText(rl[0], { x: rx + 0.22, y: yy + 0.05, w: 3.75, h: 0.28, fontSize: 10.5, bold: true, color: C.ink, fontFace: F_MONO, margin: 0 });
    s.addText(rl[1], { x: rx + 0.22, y: yy + 0.34, w: 3.75, h: 0.3, fontSize: 9, color: C.muted, fontFace: F_BODY, margin: 0 });
  });
  fit(s, "功能块可整体移动：中间方框内部改结构不影响外层判据。", { x: rx, y: 4.98, w: 4.05, h: 0.3, fontSize: 9.5, bold: true, color: C.ok, fontFace: F_BODY });
  footer(s, 6, TOTAL, false);
  setNotes(s, "逐个单元讲职责：s 是两个输入的简单和。h₁ 是“是否至少一个为 1”（和≥1 就亮），h₂ 是“是否两个都为 1”（和≥2 才亮）。输出 y 只在 h₁−h₂≥1 时为 1，即“h₁亮而h₂不亮”，也就是“恰有一个为 1”。\n\n强调：把中间这层整体当作一个功能块看，内部怎么变不影响外层判据——这也为后面的迁移讨论做铺垫。");
})();

// ═══════════════════════════ 7. 特征空间对照 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "对照 · 原空间与特征空间", "在 (h₁,h₂) 平面上，两个正例重合", false);
  // 左：原空间
  const lx = 0.7, ly = 1.7, lw = 3.3, lh = 2.7;
  card(s, lx, ly, lw, lh + 0.5, false);
  const LX = (v) => lx + 0.55 + v * 0.75;
  const LY = (v) => ly + lh - 0.35 - v * 0.75;
  s.addShape(SHP.line, { x: LX(0), y: LY(0), w: lw - 0.65, h: 0, line: { color: C.line, width: 1 } });
  s.addShape(SHP.line, { x: LX(0), y: LY(1), w: 0, h: lh - 0.55, line: { color: C.line, width: 1 } });
  s.addText("原平面 (x₁,x₂)", { x: lx, y: ly - 0.32, w: lw, h: 0.26, fontSize: 11, bold: true, color: C.ink, fontFace: F_HEAD, align: "center", margin: 0 });
  [[0, 0, 0], [0, 1, 1], [1, 0, 1], [1, 1, 0]].forEach(([a, b, cls]) => {
    const cx = LX(a), cy = LY(b);
    if (cls === 1) {
      s.addShape(SHP.roundRect, { x: cx - 0.12, y: cy - 0.12, w: 0.24, h: 0.24, rectRadius: 0.04,
        fill: { color: C.accent }, line: { color: "FFFFFF", width: 1 } });
    } else {
      s.addShape(SHP.ellipse, { x: cx - 0.12, y: cy - 0.12, w: 0.24, h: 0.24,
        fill: { color: C.brand }, line: { color: "FFFFFF", width: 1 } });
    }
    s.addText(`(${a},${b})`, { x: cx + 0.15, y: cy - 0.16, w: 0.9, h: 0.2, fontSize: 8, color: C.muted, fontFace: F_MONO, margin: 0 });
  });
  s.addText("四个点分散，类别交错", { x: lx, y: ly + lh + 0.06, w: lw, h: 0.28, fontSize: 9.5, color: C.no, fontFace: F_BODY, align: "center", margin: 0 });
  // 中：箭头
  s.addShape(SHP.rightArrow, { x: 4.15, y: 2.65, w: 0.75, h: 0.4, fill: { color: C.brandSoft }, line: { width: 0 } });
  s.addText(["隐藏层", "映射"], { x: 4.02, y: 2.28, w: 0.9, h: 0.4, fontSize: 8.5, bold: true, color: C.brand, fontFace: F_BODY, align: "center", margin: 0 });
  // 右：特征空间 (h1,h2)
  const rx = 5.05, ry = 1.7, rw = 3.3, rh = 2.7;
  card(s, rx, ry, rw, rh + 0.5, false);
  const RX = (v) => rx + 0.55 + v * 0.75;
  const RY = (v) => ry + rh - 0.35 - v * 0.75;
  s.addShape(SHP.line, { x: RX(0), y: RY(0), w: rw - 0.65, h: 0, line: { color: C.line, width: 1 } });
  s.addShape(SHP.line, { x: RX(0), y: RY(1), w: 0, h: rh - 0.55, line: { color: C.line, width: 1 } });
  s.addText("h₁", { x: RX(1) + 0.05, y: RY(0) - 0.08, w: 0.35, h: 0.2, fontSize: 9, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
  s.addText("h₂", { x: RX(0) - 0.3, y: RY(1) - 0.28, w: 0.3, h: 0.2, fontSize: 9, bold: true, color: C.ink, fontFace: F_HEAD, align: "right", margin: 0 });
  s.addText("特征平面 (h₁,h₂)", { x: rx, y: ry - 0.32, w: rw, h: 0.26, fontSize: 11, bold: true, color: C.ink, fontFace: F_HEAD, align: "center", margin: 0 });
  const feats = [
    { x: 0, y: 0, cls: 0, tag: "(0,0)" }, // 00→(0,0)
    { x: 1, y: 0, cls: 1, tag: "(1,0)" }, // 01,10→(1,0) 重合
    { x: 1, y: 1, cls: 0, tag: "(1,1)" }, // 11→(1,1)
  ];
  feats.forEach((p) => {
    const cx = RX(p.x), cy = RY(p.y);
    if (p.cls === 1) {
      s.addShape(SHP.roundRect, { x: cx - 0.13, y: cy - 0.13, w: 0.26, h: 0.26, rectRadius: 0.04,
        fill: { color: C.accent }, line: { color: "FFFFFF", width: 1 } });
    } else {
      s.addShape(SHP.ellipse, { x: cx - 0.13, y: cy - 0.13, w: 0.26, h: 0.26,
        fill: { color: C.brand }, line: { color: "FFFFFF", width: 1 } });
    }
    s.addText(p.tag, { x: cx + 0.17, y: cy - 0.16, w: 0.9, h: 0.2, fontSize: 8, color: C.muted, fontFace: F_MONO, margin: 0 });
  });
  // 重合处标注
  s.addText("两个正例重合", { x: RX(1) - 0.9, y: RY(0) + 0.04, w: 1.0, h: 0.2, fontSize: 8, bold: true, color: C.accent, fontFace: F_BODY, align: "right", margin: 0 });
  // 新分界：y=1 之上
  s.addShape(SHP.line, { x: RX(0), y: RY(0.5), w: rw - 0.65, h: 0, line: { color: C.ok, width: 2 } });
  s.addText("新分界 h₂=0.5", { x: RX(0) + 0.4, y: RY(0.5) - 0.24, w: 1.5, h: 0.2, fontSize: 8, bold: true, color: C.ok, fontFace: F_BODY, margin: 0 });
  s.addText("(0,0)在下，(1,0)与(1,1)在上，类别清晰", { x: rx, y: ry + rh + 0.06, w: rw, h: 0.28, fontSize: 9, color: C.ok, fontFace: F_BODY, align: "center", margin: 0 });
  // 说明追踪
  const bx = 0.55, by = 4.55;
  card(s, bx, by, 8.9, 0.55, false);
  s.addText([{ text: "映射：", options: { bold: true, color: C.brand } },
    { text: "00→(0,0)  01→(1,0)  10→(1,0)  11→(1,1)  ", options: { fontFace: F_MONO, color: C.ink } },
    { text: "两个正例在特征空间重合为一个点。", options: { color: C.muted } }],
    { x: bx + 0.2, y: by, w: 8.5, h: 0.55, fontSize: 10, fontFace: F_BODY, valign: "middle", margin: 0 });
  footer(s, 7, TOTAL, false);
  setNotes(s, "逐样本追踪：\n00 → s=0，h₁=0,h₂=0 → (0,0)\n01 → s=1，h₁=1,h₂=0 → (1,0)\n10 → s=1，h₁=1,h₂=0 → (1,0)\n11 → s=2，h₁=1,h₂=1 → (1,1)\n所以 01 与 10 在特征空间里落到同一点。新分界线取 h₂=0.5，下方是 0 类，上方是 1 类，完全分开。强调：映射和分界都是可追溯、可手算的。");
})();

// ═══════════════════════════ 8. 正确率对比 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "比较 · 四样本正确率", "指定规则下的演示，不是训练或泛化结果", false);
  // 原生柱状图
  const chartData = [
    {
      name: "正确率 (%)",
      labels: ["恒预测 0", "以 OR 规则的单层感知机", "上述两层网络"],
      values: [50, 75, 100],
    },
  ];
  s.addChart(pres.ChartType.bar, chartData, {
    x: 0.55, y: 1.6, w: 6.4, h: 3.35,
    barDir: "col",
    chartColors: [C.brand, C.accent, C.ok],
    showValue: true,
    dataLabelFontFace: F_BODY, dataLabelFontSize: 11, dataLabelColor: C.ink, dataLabelPosition: "outEnd",
    showLegend: false,
    valAxisMinVal: 0, valAxisMaxVal: 110, valAxisMajorUnit: 25,
    valAxisLabelFontFace: F_MONO, valAxisLabelFontSize: 9, valAxisLabelColor: C.muted,
    catAxisLabelFontFace: F_BODY, catAxisLabelFontSize: 9.5, catAxisLabelColor: C.ink,
    catAxisLabelRotate: 0,
    valGridLine: { style: "dash", color: C.line, size: 0.5 },
    catGridLine: { style: "none" },
    plotArea: { fill: { color: "FFFFFF" } },
    chartArea: { fill: { color: "FFFFFF" } },
    showTitle: false,
  });
  // 标注轴名
  s.addText("正确率 / %", { x: 0.8, y: 1.55, w: 1.4, h: 0.24, fontSize: 9, color: C.muted, fontFace: F_BODY, margin: 0 });
  // 右侧解释
  const rx = 7.15;
  const rows = [
    ["恒预测 0", "四个样本预测全 0，两对两错。", "50%", C.brand],
    ["OR 规则单层", "预测规则为 x₁ OR x₂：错判 11。", "75%", C.accent],
    ["两层网络", "按第 6 页规则：四个全对。", "100%", C.ok],
  ];
  rows.forEach((r, i) => {
    const yy = 1.6 + i * 1.12;
    card(s, rx, yy, 2.6, 0.95, false);
    s.addShape(SHP.rect, { x: rx, y: yy, w: 0.07, h: 0.95, fill: { color: r[3] }, line: { width: 0 } });
    s.addText(r[0], { x: rx + 0.2, y: yy + 0.08, w: 2.3, h: 0.28, fontSize: 10.5, bold: true, color: C.ink, fontFace: F_HEAD, margin: 0 });
    s.addText(r[1], { x: rx + 0.2, y: yy + 0.36, w: 2.3, h: 0.34, fontSize: 8.5, color: C.muted, fontFace: F_BODY, margin: 0 });
    s.addText(r[2], { x: rx + 0.2, y: yy + 0.66, w: 2.3, h: 0.24, fontSize: 13, bold: true, color: r[3], fontFace: F_MONO, margin: 0 });
  });
  // 免责说明
  card(s, 0.55, 4.75, 8.9, 0.35, false);
  s.addText("注：该对比是规则演示，不作为训练/泛化结论；实际学习系统的正确率取决于训练数据与算法。", { x: 0.7, y: 4.75, w: 8.6, h: 0.35, fontSize: 8.5, color: C.muted, fontFace: F_BODY, valign: "middle", margin: 0 });
  footer(s, 8, TOTAL, false);
  setNotes(s, "先带着学生算：恒预测 0 → (0,0),(0,1),(1,0),(1,1) 全判 0，与真值 0,1,1,0 比，对 2 个，错 2 个 = 50%。\n以 OR 规则 (x₁ OR x₂) 的单层：预测 0,1,1,1，与真值 0,1,1,0 比，错 11，得 75%。\n两层网络：预测 0,1,1,0，全对 = 100%。\n严格声明：这是对指定规则的演示，不是训练结果，不能推广为泛化性能。");
})();

// ═══════════════════════════ 9. 课堂练习 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bgDeep };
  stripe(s, true);
  header(s, "练习 · 让学生先动笔", "若输出条件改为 h₁+h₂ ≥ 1，会怎样？", true);
  // 提示卡
  const px = 0.7, py = 1.65;
  card(s, px, py, 4.4, 2.3, true);
  s.addShape(SHP.rect, { x: px, y: py, w: 0.09, h: 2.3, fill: { color: C.accentSoft }, line: { width: 0 } });
  s.addText("练习题目", { x: px + 0.25, y: py + 0.15, w: 4, h: 0.3, fontSize: 13, bold: true, color: C.inkDeep, fontFace: F_HEAD, margin: 0 });
  s.addText([
    { text: "隐藏层不变：", options: { bold: true, color: C.brandSoft } },
    { text: " h₁=1 当 s≥1，h₂=1 当 s≥2。\n", options: { color: C.mutedDeep } },
    { text: "只改输出：", options: { bold: true, color: C.brandSoft } },
    { text: " y=1 当 h₁+h₂≥1（原来是 h₁−h₂≥1）。\n", options: { color: C.mutedDeep } },
    { text: "问：", options: { bold: true, color: C.accentSoft } },
    { text: "四个输入中，哪些预测会改变？", options: { color: C.mutedDeep } },
  ], { x: px + 0.25, y: py + 0.6, w: 4.0, h: 1.55, fontSize: 11.5, fontFace: F_BODY, lineSpacingMultiple: 1.35, margin: 0 });
  // 等待区
  const wx = 5.55, wy = 1.65;
  card(s, wx, wy, 3.9, 2.3, true);
  s.addText("先动笔，再对照", { x: wx + 0.25, y: wy + 0.15, w: 3.4, h: 0.3, fontSize: 13, bold: true, color: C.inkDeep, fontFace: F_HEAD, margin: 0 });
  s.addText("列出 (h₁,h₂) 并逐行判断 y", { x: wx + 0.25, y: wy + 0.55, w: 3.4, h: 0.4, fontSize: 11, color: C.mutedDeep, fontFace: F_BODY, margin: 0 });
  const tips = ["00 → (0,0) → ?", "01 → (1,0) → ?", "10 → (1,0) → ?", "11 → (1,1) → ?"];
  tips.forEach((t, i) => {
    s.addText(t, { x: wx + 0.25, y: wy + 1.05 + i * 0.32, w: 3.3, h: 0.28, fontSize: 10.5, color: C.inkDeep, fontFace: F_MONO, margin: 0 });
  });
  // 结论只放备注
  s.addText("完整推导见教师备注。", { x: 0.7, y: 4.85, w: 8.6, h: 0.3, fontSize: 9.5, italic: true, color: C.mutedDeep, fontFace: F_BODY, margin: 0 });
  footer(s, 9, TOTAL, true);
  setNotes(s, "答案（仅备注）：\n00 → s=0 → (h₁,h₂)=(0,0) → h₁+h₂=0 <1 → y=0（不变）\n01 → s=1 → (1,0) → h₁+h₂=1 ≥1 → y=1（不变）\n10 → s=1 → (1,0) → 1 ≥1 → y=1（不变）\n11 → s=2 → (1,1) → h₁+h₂=2 ≥1 → y=1（原来是 0，改变！）\n只有 11 的预测改变，输出成为 0,1,1,1，恰是 OR 规则。可引导：可见输出层的阈值选择决定了功能；学习者可以尝试其他组合，观察得到哪些基本逻辑门。");
})();

// ═══════════════════════════ 10. 总结与迁移 ═══════════════════════════
(() => {
  const s = pres.addSlide(); s.background = { color: C.bg };
  stripe(s, false);
  header(s, "总结 · 回到开头的问题并迁移", "线性阈值的局限，与隐藏层的价值", false);
  // 左：结论卡
  const lx = 0.55, ly = 1.65;
  card(s, lx, ly, 4.35, 2.5, false);
  s.addShape(SHP.rect, { x: lx, y: ly, w: 4.35, h: 0.45, fill: { color: C.no }, line: { width: 0 } });
  s.addText("单层线性阈值", { x: lx + 0.2, y: ly, w: 4.0, h: 0.45, fontSize: 13, bold: true, color: "FFFFFF", fontFace: F_HEAD, valign: "middle", margin: 0 });
  s.addText("只能产生一条直线作为决策边界，无法分开交错的两类；中点的仿射得分矛盾说明这是结构限制，换激活函数救不了。", { x: lx + 0.22, y: ly + 0.6, w: 3.9, h: 1.85, fontSize: 11, color: C.ink, fontFace: F_BODY, lineSpacingMultiple: 1.3, margin: 0 });
  // 右：结论卡
  const rx = 5.1;
  card(s, rx, ly, 4.35, 2.5, false);
  s.addShape(SHP.rect, { x: rx, y: ly, w: 4.35, h: 0.45, fill: { color: C.ok }, line: { width: 0 } });
  s.addText("加入非线性隐藏层", { x: rx + 0.2, y: ly, w: 4.0, h: 0.45, fontSize: 13, bold: true, color: "FFFFFF", fontFace: F_HEAD, valign: "middle", margin: 0 });
  s.addText("先在隐藏层改写空间：把原始输入映射到 (h₁,h₂)；两类在新空间里线性可分，再用一条简单的直线判据即可。", { x: rx + 0.22, y: ly + 0.6, w: 3.9, h: 1.85, fontSize: 11, color: C.ink, fontFace: F_BODY, lineSpacingMultiple: 1.3, margin: 0 });
  // 迁移问题
  card(s, 0.55, 4.28, 8.9, 0.95, false);
  s.addShape(SHP.rect, { x: 0.55, y: 4.28, w: 0.09, h: 0.95, fill: { color: C.brand }, line: { width: 0 } });
  s.addText([{ text: "迁移思考：", options: { bold: true, color: C.brand } },
    { text: "“判断两个输入是否相同”能否用一个线性的分数阈值做出来？也和异或一样，说说需要怎样的额外结构。", options: { color: C.ink } }],
    { x: 0.85, y: 4.28, w: 8.4, h: 0.95, fontSize: 11.5, fontFace: F_BODY, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  footer(s, 10, TOTAL, false);
  setNotes(s, "收束开场问题：一个分数加和、过阈值就点亮的单元，只能画一条直线，所以分不开异或。关键在于：单层感知机的问题不是激活函数选错，而是决策边界始终是一条直线。\n\n而只要在中间加入隐藏层做非线性映射，原本“交错”的两类会在新空间里变得可分——映射后 01 与 10 重合，新分界取 h₂=0.5。\n\n迁移题：判断“两个输入是否相同”等价于 1−XOR，也是线性不可分的（把“相同”作为正例，正例在 (0,0) 与 (1,1)）。可以提示学生用同样的思路：先构造 h₁、h₂ 让两类在新空间分开，例如 h₁=x₁+x₂，h₂=“两者相加为1”（这一步需要若干单元组合）。不必给定完整答案，留给课后。");
})();

const OUT = "deck.pptx";
await pres.writeFile({ fileName: OUT });
console.log("WROTE", OUT, "slides=", TOTAL);
