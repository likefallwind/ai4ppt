# -*- coding: utf-8 -*-
"""
生成《感知机为什么解决不了异或问题》12分钟教学PPTX
环境：Python 3.12 + python-pptx 1.0.2
仅使用原生形状、文本框、表格、图表（可编辑）
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
import copy

# ---------- 主题 ----------
BG      = RGBColor(0x0F, 0x17, 0x2A)   # 深蓝黑背景
PANEL   = RGBColor(0x1B, 0x24, 0x3B)   # 面板
INK     = RGBColor(0xEC, 0xF1, 0xF8)   # 主文字
MUTED   = RGBColor(0x9F, 0xAE, 0xC4)   # 次文字
ACCENT  = RGBColor(0x38, 0xBD, 0xF8)   # 青蓝
ACC2    = RGBColor(0xF9, 0xA8, 0x26)   # 橙
ACC3    = RGBColor(0x34, 0xD3, 0x99)   # 绿
RED     = RGBColor(0xF8, 0x71, 0x71)   # 红
GRIDLN  = RGBColor(0x2E, 0x3B, 0x55)
W, H = 13.333, 7.5

prs = Presentation()
prs.slide_width = Inches(W)
prs.slide_height = Inches(H)
BLANK = prs.slide_layouts[6]

FONT = "Noto Sans CJK SC"

def add_slide():
    return prs.slides.add_slide(BLANK)

def rect(s, x, y, w, h, fill=None, line=None, lw=1.0, shape=MSO_SHAPE.RECTANGLE, radius=None):
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(lw)
    sp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp

def txt(s, x, y, w, h, text, size=18, color=INK, bold=False, align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP, font=FONT, italic=False, spacing=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02); tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01); tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = anchor
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing: p.space_after = Pt(spacing)
        r = p.add_run(); r.text = ln
        f = r.font
        f.name = font; f.size = Pt(size); f.bold = bold; f.italic = italic
        f.color.rgb = color
    return tb

def shape_text(sp, text, size=16, color=INK, bold=True, align=PP_ALIGN.CENTER):
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02); tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01); tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run(); r.text = ln
        f = r.font; f.name = FONT; f.size = Pt(size); f.bold = bold
        f.color.rgb = color

def header(s, num, title, sub=None):
    # 顶部装饰
    rect(s, 0, 0, W, 0.06, fill=ACCENT)
    rect(s, 0, 0.06, W, 0.02, fill=ACC2)
    txt(s, 0.55, 0.28, 1.2, 0.5, f"{num:02d}", size=28, color=ACCENT, bold=True)
    txt(s, 1.35, 0.30, 10.5, 0.55, title, size=30, color=INK, bold=True)
    if sub:
        txt(s, 1.35, 0.88, 11.2, 0.4, sub, size=14, color=MUTED)
    # 底条
    rect(s, 0, H-0.10, W, 0.10, fill=PANEL)
    txt(s, 0.55, H-0.085, 6, 0.25, "感知机 · 异或 · 10页微课", size=10, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, W-1.4, H-0.085, 0.9, 0.25, f"{num:02d} / 10", size=10, color=ACCENT, bold=True,
        anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)

def notes(s, text):
    s.notes_slide.notes_text_frame.text = text

# =====================================================================
# 第 1 页 —— 开场问题
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
# 装饰光块
rect(s, 10.2, -1.2, 5.2, 5.2, fill=PANEL, shape=MSO_SHAPE.OVAL)
rect(s, -1.5, 5.6, 5.0, 5.0, fill=PANEL, shape=MSO_SHAPE.OVAL)

header(s, 1, "两个开关，一个灯：能用一个单元解决吗？",
       "12分钟微课 · 从平面坐标出发，看单个线性阈值的边界")

# 左侧开关示意
# 两个开关
sw1 = rect(s, 1.0, 2.55, 1.2, 1.5, fill=PANEL, line=MUTED, lw=1.2, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.15)
rect(s, 1.18, 2.62, 0.84, 0.14, fill=MUTED, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, 0.9, 4.12, 1.5, 0.45, "开关 A", size=16, color=INK, bold=True, align=PP_ALIGN.CENTER)
txt(s, 0.9, 2.10, 1.5, 0.4, "x₁ ∈ {0,1}", size=13, color=MUTED, align=PP_ALIGN.CENTER)

sw2 = rect(s, 2.8, 2.55, 1.2, 1.5, fill=PANEL, line=MUTED, lw=1.2, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.15)
rect(s, 2.98, 2.62, 0.84, 0.14, fill=MUTED, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, 2.7, 4.12, 1.5, 0.45, "开关 B", size=16, color=INK, bold=True, align=PP_ALIGN.CENTER)
txt(s, 2.7, 2.10, 1.5, 0.4, "x₂ ∈ {0,1}", size=13, color=MUTED, align=PP_ALIGN.CENTER)

# 箭头到灯泡
c1 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(4.15), Inches(3.3), Inches(5.25), Inches(3.3))
c1.line.color.rgb = MUTED; c1.line.width = Pt(1.5)
c2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(4.15), Inches(2.75), Inches(5.25), Inches(3.1))
c2.line.color.rgb = MUTED; c2.line.width = Pt(1.5)

# 灯泡（用圆+发光）
bulb = rect(s, 5.35, 2.25, 1.7, 1.7, fill=ACC2, shape=MSO_SHAPE.OVAL)
rect(s, 5.78, 3.95, 0.84, 0.55, fill=MUTED, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
rect(s, 5.95, 4.5, 0.50, 0.10, fill=MUTED)
txt(s, 5.05, 4.55, 2.3, 0.45, "灯  y ∈ {0,1}", size=18, color=ACC2, bold=True, align=PP_ALIGN.CENTER)

# 右侧“一个单元”面板
panel = rect(s, 8.15, 2.15, 4.65, 3.6, fill=PANEL, line=GRIDLN, lw=1)
txt(s, 8.35, 2.30, 4.3, 0.4, "一个“判断总分达标”的单元", size=15, color=ACCENT, bold=True)
txt(s, 8.35, 2.85, 4.3, 2.4,
    "输入：x₁, x₂\n权重：w₁, w₂\n偏置：b\n\n输出 1 当且仅当\n  w₁x₁ + w₂x₂ + b ≥ 0\n否则输出 0",
    size=17, color=INK, spacing=4)

# 底部结论条
rect(s, 1.0, 5.55, 11.3, 0.9, fill=RGBColor(0x18, 0x22, 0x36), line=ACCENT, lw=1.2,
     shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
txt(s, 1.2, 5.65, 11.0, 0.7,
    "问题：恰有一个开关打开时灯亮 —— 单一线性阈值单元能实现吗？",
    size=19, color=ACC2, bold=True, anchor=MSO_ANCHOR.MIDDLE)

notes(s, "开场用生活场景引入：两个独立开关A、B，要求“恰好一个打开时灯亮”，这就是异或。\n"
         "右边写出本课要讨论的“一个单元”的数学形式：输入x1,x2，权重w1,w2，偏置b，加权和≥0输出1，否则输出0。\n"
         "先不告诉答案，让学生带着问题进入真值表和平面图。\n"
         "强调“一个单元”= 单层感知机 = 一个线性阈值。")

# =====================================================================
# 第 2 页 —— 异或定义
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 2, "异或 XOR：二者不同则为 1，相同则为 0",
       "两个输入只取 0 或 1；对照开关场景")

# 左：定义卡片
card = rect(s, 0.7, 1.5, 5.4, 4.9, fill=PANEL, line=GRIDLN, lw=1,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 0.95, 1.65, 5.0, 0.45, "定 义", size=16, color=ACCENT, bold=True)
txt(s, 0.95, 2.10, 5.0, 1.5,
    "x₁, x₂ ∈ {0, 1}\nXOR(x₁, x₂) = 1  当 x₁ ≠ x₂\nXOR(x₁, x₂) = 0  当 x₁ = x₂",
    size=20, color=INK, spacing=8)

txt(s, 0.95, 3.55, 5.0, 0.4, "与开关场景的对应", size=15, color=ACC3, bold=True)
txt(s, 0.95, 3.95, 5.0, 1.9,
    "• 0 表示“关”，1 表示“开”\n• 两开关状态不同 → 灯亮\n• 两开关状态相同 → 灯灭\n• 例：开/关 → 1；关/关 → 0",
    size=16, color=INK, spacing=5)

# 右：XOR 符号方框 + 两个输入箭头
box = rect(s, 8.3, 2.5, 2.3, 1.9, fill=ACCENT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18)
shape_text(box, "XOR", size=34, color=BG, bold=True)
# 输入箭头
c1 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(6.75), Inches(2.95), Inches(8.25), Inches(3.15))
c1.line.color.rgb = ACC3; c1.line.width = Pt(2.2)
c2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(6.75), Inches(3.95), Inches(8.25), Inches(3.75))
c2.line.color.rgb = ACC3; c2.line.width = Pt(2.2)
txt(s, 6.0, 2.65, 0.9, 0.4, "x₁", size=20, color=ACC3, bold=True, align=PP_ALIGN.RIGHT)
txt(s, 6.0, 3.65, 0.9, 0.4, "x₂", size=20, color=ACC3, bold=True, align=PP_ALIGN.RIGHT)
# 输出箭头
c3 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(10.7), Inches(3.45), Inches(11.9), Inches(3.45))
c3.line.color.rgb = ACC2; c3.line.width = Pt(2.2)
txt(s, 11.85, 3.20, 1.2, 0.5, "y", size=22, color=ACC2, bold=True)

# 底部提示
txt(s, 0.7, 6.55, 12.0, 0.5,
    "四个输入组合穷尽所有情况：00、01、10、11。下一页列出完整真值表。",
    size=15, color=MUTED, italic=True)

notes(s, "本页给出异或的严格定义：两个输入取0/1，二者不同输出1，相同输出0。\n"
         "把0/1对应到开关的关/开，帮助学生建立直觉：恰有一个开→灯亮。\n"
         "强调输入只有四种组合，穷尽所有情况，为下一页真值表做铺垫。\n"
         "右侧符号图是功能示意，不涉及内部实现。")

# =====================================================================
# 第 3 页 —— 真值表（原生表格，可编辑）
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 3, "原生真值表：四种输入组合", "每一行是一个样本；输出列就是 XOR 标签")

rows, cols = 5, 3
tbl_x, tbl_y = 3.4, 1.55
tbl_w, tbl_h = 6.5, 4.2
gt = s.shapes.add_table(rows, cols, Inches(tbl_x), Inches(tbl_y), Inches(tbl_w), Inches(tbl_h))
table = gt.table

# 关闭默认样式带状
tbl = gt._element.graphic.graphicData.tbl
tblPr = tbl.tblPr
tblPr.set('firstRow', '0'); tblPr.set('bandRow', '0')

# 列宽
table.columns[0].width = Inches(2.0)
table.columns[1].width = Inches(2.0)
table.columns[2].width = Inches(2.5)
for i in range(rows):
    table.rows[i].height = Inches(0.84)

data = [
    ["x₁", "x₂", "XOR"],
    ["0", "0", "0"],
    ["0", "1", "1"],
    ["1", "0", "1"],
    ["1", "1", "0"],
]
for r in range(rows):
    for c in range(cols):
        cell = table.cell(r, c)
        cell.text = ""
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run(); run.text = data[r][c]
        f = run.font; f.name = FONT
        f.size = Pt(24 if r == 0 else 26)
        f.bold = (r == 0) or (c == 2)
        if r == 0:
            f.color.rgb = ACCENT
        elif c == 2:
            f.color.rgb = ACC2 if data[r][c] == "1" else MUTED
        else:
            f.color.rgb = INK
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        # 填充
        if r == 0:
            fill_rgb = RGBColor(0x1B, 0x24, 0x3B)
        else:
            fill_rgb = PANEL if r % 2 == 1 else RGBColor(0x16, 0x1F, 0x34)
        cell.fill.solid(); cell.fill.fore_color.rgb = fill_rgb
        # 边框通过 XML
        tcPr = cell._tc.get_or_add_tcPr()
        from pptx.oxml.ns import qn as _qn
        for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
            ln = tcPr.find(_qn(tag))
            if ln is None:
                ln = tcPr.makeelement(_qn(tag), {})
                tcPr.append(ln)
            ln.set('w', '9525')
            ln.set('cap', 'flat'); ln.set('cmpd', 'sng'); ln.set('algn', 'ctr')
            # 清除旧子元素
            for child in list(ln):
                ln.remove(child)
            sf = ln.makeelement(_qn('a:solidFill'), {})
            clr = sf.makeelement(_qn('a:srgbClr'), {'val': '2E3B55'})
            sf.append(clr); ln.append(sf)

# 右侧讲解
p = rect(s, 10.25, 1.55, 2.55, 4.2, fill=PANEL, line=GRIDLN, lw=1,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 10.45, 1.70, 2.2, 0.4, "读表要点", size=15, color=ACC3, bold=True)
txt(s, 10.45, 2.15, 2.2, 3.4,
    "四行 =\n四个样本\n\n输出为 1 的\n有两行：\n01 与 10",
    size=16, color=INK, spacing=4)

txt(s, 0.7, 6.25, 12.0, 0.5,
    "注意：01 和 10 输出 1，是本课两类“正例”；00 和 11 输出 0，是“负例”。",
    size=15, color=MUTED, italic=True)

notes(s, "表格是原生 PowerPoint 表格，学生/教师可直接改数字。\n"
         "逐行读：00→0，01→1，10→1，11→0。\n"
         "强调只有两种正例（01、10）和两种负例（00、11），这是后面画平面图的依据。\n"
         "表格样式故意不用默认带状，保证深色主题统一。")

# =====================================================================
# 第 4 页 —— 平面上的四个点
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 4, "在平面上标出四个点：x₁ 横轴，x₂ 纵轴", "形状区分类别，不只靠颜色")

# 坐标区
ox, oy, size_ = 1.3, 1.35, 4.6
plot = rect(s, ox, oy, size_, size_, fill=RGBColor(0x12, 0x1B, 0x2E), line=GRIDLN, lw=1.2)

def px(v): return ox + (0.12 + v*0.82) * size_ - 0.08
def py(v): return oy + size_ - (0.12 + v*0.82) * size_ - 0.08

# 网格线
for i in range(1, 4):
    v = i / 4.0
    # 竖线
    gx = ox + v * size_
    l = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(gx), Inches(oy+0.12), Inches(gx), Inches(oy+size_-0.12))
    l.line.color.rgb = GRIDLN; l.line.width = Pt(0.8)
    ly = oy + v * size_
    l2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.12), Inches(ly), Inches(ox+size_-0.12), Inches(ly))
    l2.line.color.rgb = GRIDLN; l2.line.width = Pt(0.8)

# 坐标轴粗线
ax_h = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.12), Inches(oy+size_-0.42), Inches(ox+size_-0.12), Inches(oy+size_-0.42))
ax_h.line.color.rgb = MUTED; ax_h.line.width = Pt(2)
ax_v = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.42), Inches(oy+0.12), Inches(ox+0.42), Inches(oy+size_-0.12))
ax_v.line.color.rgb = MUTED; ax_v.line.width = Pt(2)

# 轴刻度
for v in [0, 1]:
    xg = px(v)
    txt(s, xg-0.25, oy+size_-0.38, 0.5, 0.3, str(v), size=14, color=MUTED,
        align=PP_ALIGN.CENTER, bold=True)
for v in [0, 1]:
    yg = py(v)
    txt(s, ox+0.08, yg-0.15, 0.32, 0.3, str(v), size=14, color=MUTED,
        align=PP_ALIGN.CENTER, bold=True)

txt(s, ox+1.4, oy+size_-0.38, 1.8, 0.32, "x₁ →", size=14, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)
txt(s, ox-0.02, oy+1.5, 0.36, 1.0, "x₂\n↑", size=14, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

# 四个点
pts = [
    (0, 0, "0", 0), (0, 1, "0", 1), (1, 0, "0", 1), (1, 1, "0", 0)
]
# 样本：(x1,x2,输出)
samples = [((0,0), 0), ((0,1), 1), ((1,0), 1), ((1,1), 0)]
for (x1, x2), y in samples:
    cx, cy = px(x1), py(x2)
    if y == 1:
        # 正例：菱形 + 实心橙
        d = rect(s, cx-0.32, cy-0.32, 0.64, 0.64, fill=ACC2, line=ACC2, lw=1, shape=MSO_SHAPE.DIAMOND)
    else:
        # 负例：空心圆
        d = rect(s, cx-0.32, cy-0.32, 0.64, 0.64, fill=RGBColor(0x1B,0x24,0x3B), line=ACC3, lw=2.2, shape=MSO_SHAPE.OVAL)
    # 标签
    lbl_y = cy-0.75 if x2 == 1 else cy+0.35
    txt(s, cx-0.8, (cy-0.78 if x2==1 else cy+0.36), 1.6, 0.35,
        f"({x1},{x2})", size=13, color=INK, align=PP_ALIGN.CENTER, bold=True)
    # 输出值小标记
    txt(s, cx-0.8, lbl_y+0.22, 1.6, 0.3, f"y={y}", size=12,
        color=ACC2 if y==1 else ACC3, align=PP_ALIGN.CENTER, bold=True)

# 图例
leg = rect(s, 6.35, 1.45, 3.2, 1.55, fill=PANEL, line=GRIDLN, lw=1,
           shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
rect(s, 6.55, 1.75, 0.36, 0.36, fill=ACC2, shape=MSO_SHAPE.DIAMOND)
txt(s, 7.05, 1.72, 2.4, 0.4, "正例 y=1（01,10）", size=14, color=INK, bold=True)
rect(s, 6.55, 2.35, 0.36, 0.36, fill=RGBColor(0x1B,0x24,0x3B), line=ACC3, lw=2.2, shape=MSO_SHAPE.OVAL)
txt(s, 7.05, 2.32, 2.4, 0.4, "负例 y=0（00,11）", size=14, color=INK, bold=True)

# 右侧说明
panel2 = rect(s, 6.35, 3.35, 3.2, 2.75, fill=PANEL, line=GRIDLN, lw=1,
              shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
txt(s, 6.55, 3.50, 2.85, 0.4, "看图任务", size=15, color=ACC3, bold=True)
txt(s, 6.55, 3.95, 2.85, 2.1,
    "• 橙色菱形 = y=1\n• 绿色空心圆 = y=0\n• 两类点交替分布\n• 试着画一条直线\n  把两类分开？",
    size=15, color=INK, spacing=4)

# 右下提示
txt(s, 9.75, 5.2, 3.2, 1.2,
    "类别不能只靠颜色\n形状 + 标签双重编码",
    size=14, color=MUTED, italic=True, align=PP_ALIGN.LEFT)

notes(s, "把真值表四行搬到平面：横轴x1，纵轴x2，四个点只能在(0,0),(0,1),(1,0),(1,1)。\n"
         "用形状编码类别：菱形=正例y=1，空心圆=负例y=0，避免只靠颜色。\n"
         "让学生观察：正例在对角线两端，负例也在另一条对角线两端，两类交错。\n"
         "这页只做可视化，不画分界线。下一页证明“任意直线都分不开”。")

# =====================================================================
# 第 5 页 —— 任意直线分不开（含中点论证）
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 5, "为什么任意直线都分不开？", "仿射得分在中点 = 两端得分的平均值")

# 左：平面图（重复四点 + 尝试直线）
ox, oy, size_ = 0.75, 1.35, 4.35
plot = rect(s, ox, oy, size_, size_, fill=RGBColor(0x12, 0x1B, 0x2E), line=GRIDLN, lw=1.2)

def px2(v): return ox + (0.12 + v*0.80) * size_ - 0.07
def py2(v): return oy + size_ - (0.12 + v*0.80) * size_ - 0.07

# 网格
for i in range(1, 4):
    v = i / 4.0
    gx = ox + v * size_
    l = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(gx), Inches(oy+0.12), Inches(gx), Inches(oy+size_-0.12))
    l.line.color.rgb = GRIDLN; l.line.width = Pt(0.8)
    ly = oy + v * size_
    l2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.12), Inches(ly), Inches(ox+size_-0.12), Inches(ly))
    l2.line.color.rgb = GRIDLN; l2.line.width = Pt(0.8)

# 坐标轴
ax_h = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.12), Inches(oy+size_-0.38), Inches(ox+size_-0.12), Inches(oy+size_-0.38))
ax_h.line.color.rgb = MUTED; ax_h.line.width = Pt(2)
ax_v = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.38), Inches(oy+0.12), Inches(ox+0.38), Inches(oy+size_-0.12))
ax_v.line.color.rgb = MUTED; ax_v.line.width = Pt(2)

# 刻度
for v in [0,1]:
    txt(s, px2(v)-0.22, oy+size_-0.34, 0.44, 0.28, str(v), size=13, color=MUTED, align=PP_ALIGN.CENTER, bold=True)
    txt(s, ox+0.06, py2(v)-0.14, 0.30, 0.28, str(v), size=13, color=MUTED, align=PP_ALIGN.CENTER, bold=True)
txt(s, ox+1.2, oy+size_-0.34, 1.6, 0.28, "x₁ →", size=13, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)
txt(s, ox-0.02, oy+1.4, 0.32, 0.9, "x₂\n↑", size=13, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

samples = [((0,0),0), ((0,1),1), ((1,0),1), ((1,1),0)]
for (x1,x2), y in samples:
    cx, cy = px2(x1), py2(x2)
    if y==1:
        rect(s, cx-0.28, cy-0.28, 0.56, 0.56, fill=ACC2, line=ACC2, lw=1, shape=MSO_SHAPE.DIAMOND)
    else:
        rect(s, cx-0.28, cy-0.28, 0.56, 0.56, fill=RGBColor(0x1B,0x24,0x3B), line=ACC3, lw=2.0, shape=MSO_SHAPE.OVAL)

# 尝试的直线（穿越两点之间，仍分开失败）
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.55), Inches(oy+0.55), Inches(ox+size_-0.55), Inches(oy+size_-0.55))
line.line.color.rgb = RED; line.line.width = Pt(2.2); line.line.dash_style = 5

# 中点
mx, my = px2(0.5), py2(0.5)
mid = rect(s, mx-0.30, my-0.30, 0.60, 0.60, fill=ACCENT, line=ACCENT, lw=1.5, shape=MSO_SHAPE.OVAL)
txt(s, mx-0.9, my+0.36, 1.8, 0.3, "中点 (0.5, 0.5)", size=12, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

# 右：论证
p = rect(s, 5.55, 1.35, 7.1, 5.1, fill=PANEL, line=GRIDLN, lw=1,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
txt(s, 5.75, 1.50, 6.7, 0.4, "感知机输出规则", size=15, color=ACCENT, bold=True)
txt(s, 5.75, 1.95, 6.7, 0.7,
    "y = 1 当且仅当  w₁x₁ + w₂x₂ + b ≥ 0",
    size=19, color=INK, bold=True)

txt(s, 5.75, 2.70, 6.7, 0.4, "关键矛盾（反证）", size=15, color=ACC2, bold=True)
txt(s, 5.75, 3.10, 6.7, 2.25,
    "1) 任一方向的得分 F(x) = w₁x₁+w₂x₂+b 是仿射函数。\n"
    "2) F 在两点中点 = 两端点 F 值的平均：\n"
    "     F((0.5,0.5)) = [F(0,1)+F(1,0)] / 2\n"
    "     F((0.5,0.5)) = [F(0,0)+F(1,1)] / 2\n"
    "3) 若 (0,1) 与 (1,0) 判为 1 ⇒ 两端 F ≥ 0 ⇒ 中点 F ≥ 0。\n"
    "4) 若 (0,0) 与 (1,1) 判为 0 ⇒ 两端 F < 0 ⇒ 中点 F < 0。\n"
    "5) 同一个中点既要 F ≥ 0 又要 F < 0，矛盾。",
    size=14.5, color=INK, spacing=3)

txt(s, 5.75, 5.55, 6.7, 0.75,
    "因此：任何直线 / 任何单层感知机，都无法实现 XOR。",
    size=17, color=RED, bold=True)

notes(s, "这是本课核心证明。左侧画一条任意尝试的直线（虚线），显然无法让同一侧只有一种类别。\n"
         "但严谨论证不能只靠“看起来”。用仿射函数的中点性质：\n"
         "正例(0,1)和(1,0)的中点(0.5,0.5)，其得分等于两个正例得分的平均，所以必≥0（因为两个正例得分都≥0）。\n"
         "负例(0,0)和(1,1)的中点也是(0.5,0.5)，其得分等于两个负例得分平均，而两个负例得分都<0，所以必<0。\n"
         "同一个点不可能同时≥0且<0。矛盾。\n"
         "所以不存在任何(w1,w2,b)能实现XOR。注意：这里只用到加权和是仿射函数这一事实。")

# =====================================================================
# 第 6 页 —— 两层网络结构
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 6, "两层网络：用隐藏单元构造特征", "s = x₁+x₂；两个隐藏单元做区间检测")

# 网络图区域
# 输入
in1 = rect(s, 0.9, 2.55, 1.25, 0.65, fill=PANEL, line=ACCENT, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
shape_text(in1, "x₁", size=18, color=ACCENT)
in2 = rect(s, 0.9, 3.75, 1.25, 0.65, fill=PANEL, line=ACCENT, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
shape_text(in2, "x₂", size=18, color=ACCENT)

# 隐藏层
h1 = rect(s, 4.0, 2.15, 1.55, 0.75, fill=RGBColor(0x16,0x33,0x2A), line=ACC3, lw=1.6, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
shape_text(h1, "h₁", size=18, color=ACC3)
h2 = rect(s, 4.0, 3.65, 1.55, 0.75, fill=RGBColor(0x16,0x33,0x2A), line=ACC3, lw=1.6, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
shape_text(h2, "h₂", size=18, color=ACC3)

# 输出
out = rect(s, 7.6, 2.85, 1.35, 0.75, fill=RGBColor(0x3A,0x2A,0x12), line=ACC2, lw=1.8, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
shape_text(out, "y", size=20, color=ACC2)

# 连接线：输入→隐藏
for (a,b) in [(in1,h1),(in1,h2),(in2,h1),(in2,h2)]:
    x1_, y1_ = a.left/914400 + a.width/914400, a.top/914400 + a.height/914400/2
    x2_, y2_ = b.left/914400, b.top/914400 + b.height/914400/2
    cn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1_), Inches(y1_), Inches(x2_), Inches(y2_))
    cn.line.color.rgb = MUTED; cn.line.width = Pt(1.2)
# 隐藏→输出
for a in [h1,h2]:
    x1_ = a.left/914400 + a.width/914400
    y1_ = a.top/914400 + a.height/914400/2
    x2_ = out.left/914400
    y2_ = out.top/914400 + out.height/914400/2
    cn = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1_), Inches(y1_), Inches(x2_), Inches(y2_))
    cn.line.color.rgb = MUTED; cn.line.width = Pt(1.2)

# 注释
txt(s, 1.9, 1.65, 2.0, 0.4, "输入层", size=13, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)
txt(s, 4.15, 1.30, 1.3, 0.4, "隐藏层", size=13, color=ACC3, bold=True, align=PP_ALIGN.CENTER)
txt(s, 7.65, 2.35, 1.2, 0.4, "输出层", size=13, color=ACC2, bold=True, align=PP_ALIGN.CENTER)

# 右侧规则面板
p = rect(s, 9.55, 1.35, 3.15, 5.15, fill=PANEL, line=GRIDLN, lw=1,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 9.72, 1.48, 2.85, 0.35, "各单元规则", size=14, color=ACCENT, bold=True)
txt(s, 9.72, 1.88, 2.85, 4.5,
    "s  = x₁ + x₂\n\n"
    "h₁ = 1  当 s ≥ 1\n      0  否则\n\n"
    "h₂ = 1  当 s ≥ 2\n      0  否则\n\n"
    "y  = 1  当 h₁−h₂ ≥ 1\n     0  否则",
    size=14.5, color=INK, spacing=3)

# 底部讲解条
rect(s, 0.9, 5.35, 8.1, 1.25, fill=RGBColor(0x18,0x22,0x36), line=GRIDLN, lw=1,
     shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
txt(s, 1.05, 5.45, 7.8, 1.05,
    "s 统计开了几个开关：0/1/2。\n"
    "h₁ 检测 s≥1（至少开一个）；h₂ 检测 s≥2（两个都开）。\n"
    "y = h₁ − h₂：恰好一个开时 h₁=1, h₂=0 ⇒ y=1。",
    size=14, color=INK, spacing=2)

txt(s, 9.55, 6.55, 3.2, 0.35, "隐藏层 = 可移动的特征块", size=11, color=MUTED, italic=True, align=PP_ALIGN.RIGHT)

notes(s, "结构：2输入 → 2隐藏 → 1输出。\n"
         "s = x1 + x2，表示开了几个开关（0,1,2）。\n"
         "h1是阈值1：s≥1时输出1，即“至少开一个”。\n"
         "h2是阈值2：s≥2时输出1，即“两个都开”。\n"
         "输出 y = 1 iff h1-h2 ≥ 1，也就是 h1=1且h2=0，正好是“恰好一个开”。\n"
         "关键观念：隐藏层把原始输入映射成新的特征(h1,h2)，这一段可以整体看成一个“特征块”。\n"
         "注意这里每个隐藏单元仍是线性阈值单元，但组合起来就超出了单个线性阈值的表达能力。")

# =====================================================================
# 第 7 页 —— 特征平面映射
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 7, "映射到 (h₁, h₂) 平面：正例重合了", "四个样本逐一追踪，新分界线出现")

# 左平面 (x1,x2)
ox, oy, size_ = 0.75, 1.55, 3.55
plot = rect(s, ox, oy, size_, size_, fill=RGBColor(0x12,0x1B,0x2E), line=GRIDLN, lw=1.2)
def px3(v): return ox + (0.14 + v*0.72) * size_ - 0.06
def py3(v): return oy + size_ - (0.14 + v*0.72) * size_ - 0.06
for i in range(1,4):
    v = i/4.0
    gx = ox+v*size_; l = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(gx), Inches(oy+0.10), Inches(gx), Inches(oy+size_-0.10))
    l.line.color.rgb=GRIDLN; l.line.width=Pt(0.8)
    ly = oy+v*size_; l2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(ox+0.10), Inches(ly), Inches(ox+size_-0.10), Inches(ly))
    l2.line.color.rgb=GRIDLN; l2.line.width=Pt(0.8)
txt(s, ox+1.0, oy+size_-0.30, 1.5, 0.25, "x₁ 原始平面", size=12, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

samples = [((0,0),0),((0,1),1),((1,0),1),((1,1),0)]
for (x1,x2), y in samples:
    cx, cy = px3(x1), py3(x2)
    if y==1:
        rect(s, cx-0.26, cy-0.26, 0.52, 0.52, fill=ACC2, line=ACC2, lw=1, shape=MSO_SHAPE.DIAMOND)
    else:
        rect(s, cx-0.26, cy-0.26, 0.52, 0.52, fill=RGBColor(0x1B,0x24,0x3B), line=ACC3, lw=2.0, shape=MSO_SHAPE.OVAL)
    txt(s, cx-0.4, cy-0.55 if x2==1 else cy+0.28, 0.8, 0.25, f"{x1}{x2}", size=11, color=INK, bold=True, align=PP_ALIGN.CENTER)

# 中间映射箭头
arr = rect(s, 4.35, 3.05, 0.95, 0.55, fill=ACCENT, shape=MSO_SHAPE.RIGHT_ARROW)
txt(s, 4.30, 3.65, 1.05, 0.35, "映射", size=11, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

# 右平面 (h1,h2)
hx, hy, hs = 5.55, 1.55, 3.55
hplot = rect(s, hx, hy, hs, hs, fill=RGBColor(0x11,0x24,0x1E), line=GRIDLN, lw=1.2)
def hpx(v): return hx + (0.14 + v*0.72) * hs - 0.06
def hpy(v): return hy + hs - (0.14 + v*0.72) * hs - 0.06
# 轴标签
txt(s, hx+0.10, hy+hs-0.30, 0.6, 0.25, "0", size=11, color=MUTED, bold=True)
txt(s, hx+hs-0.55, hy+hs-0.30, 0.5, 0.25, "h₁→", size=12, color=ACC3, bold=True)
txt(s, hx-0.05, hy+0.25, 0.35, 0.6, "h₂\n↑", size=11, color=ACC3, bold=True)

# 映射后的点：00->(0,0), 01->(1,0), 10->(1,0), 11->(1,1)
hpts = [((0,0),"00",0), ((1,0),"01",1), ((1,0),"10",1), ((1,1),"11",0)]
# 先画下层的圆、后画重合的正例
for (h1,h2), lbl, y in hpts:
    cx, cy = hpx(h1), hpy(h2)
    if y==1:
        continue
    rect(s, cx-0.26, cy-0.26, 0.52, 0.52, fill=RGBColor(0x1B,0x24,0x3B), line=ACC3, lw=2.0, shape=MSO_SHAPE.OVAL)
    txt(s, cx+0.30, cy-0.05, 0.6, 0.3, f"{lbl}", size=11, color=ACC3, bold=True)

# 正例 (1,0) 重合：先画 01 菱形，再叠加 10 标记
cx, cy = hpx(1), hpy(0)
rect(s, cx-0.28, cy-0.28, 0.56, 0.56, fill=ACC2, line=ACC2, lw=1, shape=MSO_SHAPE.DIAMOND)
txt(s, cx-0.95, cy-0.26, 0.75, 0.5, "01,10", size=11, color=ACC2, bold=True, align=PP_ALIGN.RIGHT)
txt(s, cx-0.95, cy+0.05, 0.75, 0.25, "重合", size=10, color=ACC2, align=PP_ALIGN.RIGHT, italic=True)

# (1,1) 负例标签
cx11, cy11 = hpx(1), hpy(1)
txt(s, cx11+0.30, cy11-0.05, 0.8, 0.3, "11", size=11, color=ACC3, bold=True)

# 新分界线：h1 - h2 = 1 即 h2 = h1 - 1，在平面中经过(1,0)和(0,?)的线；实际把(1,0)与(1,1),(0,0)分开
# 画水平线 h2 = 0.5，即 h1-h2≥0.5 的效果；这里 y=1 iff h1-h2≥1 等价于 h2 ≤ h1-1 仅对离散点
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(hx+0.20), Inches(hpy(0.5)), Inches(hx+hs-0.20), Inches(hpy(0.5)))
line.line.color.rgb = RED; line.line.width = Pt(2.0); line.line.dash_style = 4
txt(s, hx+1.0, hpy(0.5)-0.42, 1.8, 0.3, "新分界：h₁−h₂ = 1", size=11, color=RED, bold=True, align=PP_ALIGN.CENTER)

# 右下说明
panel = rect(s, 9.55, 1.55, 3.2, 5.0, fill=PANEL, line=GRIDLN, lw=1,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 9.72, 1.68, 2.9, 0.35, "逐样本追踪", size=14, color=ACC3, bold=True)
txt(s, 9.72, 2.08, 2.9, 2.6,
    "00 → (0,0)  y=0\n"
    "01 → (1,0)  y=1\n"
    "10 → (1,0)  y=1\n"
    "11 → (1,1)  y=0",
    size=14, color=INK, spacing=3)
txt(s, 9.72, 4.25, 2.9, 2.1,
    "两个正例在特征平面\n合并为同一个点。\n\n线性分界只需把\n这一个点与两个负例\n分开即可。",
    size=13, color=MUTED, spacing=3)

notes(s, "左：原始(x1,x2)平面，四个点交错，两类无法用直线分开。\n"
         "右：把每个样本送进隐藏层，得到(h1,h2)。映射关系：\n"
         "00→(0,0)；01→(1,0)；10→(1,0)；11→(1,1)。\n"
         "关键：01和10两个正例在特征平面重合到(1,0)！\n"
         "在(h1,h2)平面里，负例是(0,0)和(1,1)，正例是(1,0)。\n"
         "红色虚线示意 h1-h2=1 的分界，可以把这些离散点正确分类。\n"
         "注意这只是对四个离散样本有效，不能外推为任意输入的泛化。")

# =====================================================================
# 第 8 页 —— 正确率对比柱状图（可编辑原生图表）
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 8, "四个样本上的正确率对比", "指定规则演示，不作训练/泛化结论")

# 图表
chart_data = CategoryChartData()
chart_data.categories = ["恒预测 0", "单层感知机 (OR)", "两层网络 (XOR)"]
chart_data.add_series("正确率 (%)", (50, 75, 100))

gframe = s.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    Inches(0.9), Inches(1.55), Inches(7.6), Inches(4.85),
    chart_data
)
chart = gframe.chart
chart.has_legend = False
chart.has_title = False

plot = chart.plots[0]
plot.gap_width = 80
plot.vary_by_categories = False
plot.overlap = -10

# 数据标签
plot.has_data_labels = True
dl = plot.data_labels
dl.number_format = '0"%"'
dl.number_format_is_linked = False
dl.font.size = Pt(14); dl.font.bold = True
dl.font.color.rgb = INK
dl.font.name = FONT
dl.position = None

# 颜色
ser = chart.series[0]
colors = [MUTED, ACC2, ACC3]
for i, c in enumerate(colors):
    pt = ser.points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = c
    pt.format.line.fill.background()

# 坐标轴
cat_ax = chart.category_axis
val_ax = chart.value_axis
cat_ax.has_major_gridlines = False
val_ax.has_major_gridlines = True
val_ax.has_minor_gridlines = False
val_ax.maximum_scale = 110
val_ax.minimum_scale = 0
val_ax.major_unit = 25
val_ax.tick_labels.font.size = Pt(13)
val_ax.tick_labels.font.color.rgb = MUTED
val_ax.tick_labels.font.name = FONT
cat_ax.tick_labels.font.size = Pt(13)
cat_ax.tick_labels.font.bold = True
cat_ax.tick_labels.font.color.rgb = INK
cat_ax.tick_labels.font.name = FONT

# 网格线颜色（通过 XML）
val_ax.format.line.color.rgb = GRIDLN
val_ax.major_gridlines.format.line.color.rgb = GRIDLN
val_ax.major_gridlines.format.line.width = Pt(0.75)

# 右侧说明
p = rect(s, 8.85, 1.55, 3.9, 4.85, fill=PANEL, line=GRIDLN, lw=1,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04)
txt(s, 9.02, 1.70, 3.6, 0.35, "三条规则", size=14, color=ACCENT, bold=True)
txt(s, 9.02, 2.10, 3.6, 2.5,
    "• 恒预测 0\n  正确 2/4 = 50%\n\n"
    "• 以 OR 规则的单层感知机\n  (x₁+x₂≥1) 正确 3/4 = 75%",
    size=14, color=INK, spacing=3)
txt(s, 9.02, 4.05, 3.6, 2.1,
    "• 上述两层网络\n  正确 4/4 = 100%",
    size=14, color=ACC3, bold=True, spacing=3)
txt(s, 9.02, 5.85, 3.6, 0.5, "演示：固定规则，不是训练结果", size=11, color=MUTED, italic=True)

# 底部结论
txt(s, 0.9, 6.55, 8.0, 0.5,
    "同一批四个样本：单层线性阈值上限 75%，两层网络可达 100%。",
    size=14, color=MUTED, italic=True)

notes(s, "柱状图是原生可编辑图表。\n"
         "三个规则：恒预测0得50%；OR规则(x1+x2≥1)得75%（只有11判错成1，或01/10/11判1，00判0）。\n"
         "更准确地说：OR规则对00→0，01→1，10→1，11→1；XOR期望11→0，所以错一个，3/4=75%。\n"
         "两层网络对四个样本全对，100%。\n"
         "强调这是人为指定规则的演示，不代表训练得到，也不能外推到任意输入或泛化。")

# =====================================================================
# 第 9 页 —— 课堂练习
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
header(s, 9, "课堂练习：把输出条件改成 h₁+h₂ ≥ 1", "30秒思考，然后一起看推导")

# 问题卡
q = rect(s, 1.1, 1.65, 11.15, 2.25, fill=PANEL, line=ACC2, lw=1.5,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
txt(s, 1.35, 1.80, 10.7, 0.4, "练 习", size=15, color=ACC2, bold=True)
txt(s, 1.35, 2.25, 10.7, 1.4,
    "保持隐藏层 h₁、h₂ 的规则不变，只把输出条件改为\n"
    "        y = 1  当且仅当  h₁ + h₂ ≥ 1\n"
    "问：哪个输入样本的预测会改变？改变后的整体功能是什么？",
    size=19, color=INK, spacing=8)

# 提示区
hint = rect(s, 1.1, 4.15, 11.15, 1.2, fill=RGBColor(0x18,0x22,0x36), line=GRIDLN, lw=1,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
txt(s, 1.3, 4.25, 10.8, 1.0,
    "提示：先在表里写出每个样本进入隐藏层后的 (h₁, h₂)，再代入新条件。",
    size=15, color=ACC3, spacing=3)

# 小表格（手工绘制，原生形状）
tbl_x, tbl_y = 1.1, 5.55
cells = [
    ["样本", "h₁", "h₂", "h₁+h₂", "新 y"],
    ["00", "0", "0", "0", "0"],
    ["01", "1", "0", "1", "1"],
    ["10", "1", "0", "1", "1"],
    ["11", "1", "1", "2", "?"],
]
cw, ch = 1.55, 0.34
for r in range(5):
    for c in range(5):
        x = tbl_x + c*cw
        y = tbl_y + r*ch
        val = cells[r][c]
        fillc = PANEL if r == 0 else (RGBColor(0x1B,0x24,0x3B) if r%2==0 else RGBColor(0x16,0x1F,0x34))
        if r == 4 and c == 4:
            fillc = RGBColor(0x3A,0x2A,0x12)
        box = rect(s, x, y, cw, ch, fill=fillc, line=GRIDLN, lw=0.8)
        col = ACCENT if r==0 else (ACC2 if (r==4 and c==4) else INK)
        if r==4 and c==4:
            txt(s, x+0.02, y+0.03, cw-0.04, ch-0.06, val, size=13, color=ACC2, bold=True, align=PP_ALIGN.CENTER)
        else:
            txt(s, x+0.02, y+0.03, cw-0.04, ch-0.06, val, size=12 if r>0 else 12,
                color=col, bold=(r==0), align=PP_ALIGN.CENTER)

# 右侧提示
txt(s, 9.35, 5.55, 2.95, 1.2,
    "先别急着看答案：\n自己填完最后一格。",
    size=13, color=MUTED, italic=True)

notes(s, "答案与推导（只放备注，不投影）：\n"
         "隐藏层输出：00→(0,0)，01→(1,0)，10→(1,0)，11→(1,1)。\n"
         "新条件 h1+h2≥1：\n"
         "00: 0+0=0 <1 → y=0（不变）\n"
         "01: 1+0=1 ≥1 → y=1（不变）\n"
         "10: 1+0=1 ≥1 → y=1（不变）\n"
         "11: 1+1=2 ≥1 → y=1（由0变为1）\n"
         "所以只有输入11的预测改变：从0变为1。\n"
         "改变后整体功能变成 OR（00→0，其余→1）。\n"
         "可追问：为什么同样的隐藏层，换一个输出规则就得到不同功能？因为输出层仍是可学习的线性阈值。")

# =====================================================================
# 第 10 页 —— 总结
# =====================================================================
s = add_slide()
rect(s, 0, 0, W, H, fill=BG)
# 装饰
rect(s, 9.8, -1.3, 5.0, 5.0, fill=PANEL, shape=MSO_SHAPE.OVAL)

header(s, 10, "回到开头：能用一个单元解决吗？", "不能；但加上隐藏层可以")

# 左：回答
ans = rect(s, 0.85, 1.55, 6.0, 4.9, fill=PANEL, line=ACCENT, lw=1.4,
           shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 1.05, 1.70, 5.6, 0.45, "回答", size=16, color=ACCENT, bold=True)
txt(s, 1.05, 2.18, 5.6, 1.25,
    "一个感知机（单个线性阈值）\n不能实现 XOR。",
    size=22, color=RED, bold=True, spacing=4)
txt(s, 1.05, 3.55, 5.6, 2.7,
    "• 四个点在原平面中交错，任意直线都分不开。\n"
    "• 中点论证：同一中点必须同时 ≥0 和 <0，矛盾。\n"
    "• 两层网络用 h₁、h₂ 把正例合并，再用线性输出分开。",
    size=15, color=INK, spacing=5)

# 右：迁移
trans = rect(s, 6.95, 1.55, 5.5, 4.9, fill=PANEL, line=ACC3, lw=1.4,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
txt(s, 7.15, 1.70, 5.1, 0.45, "迁移：判断两输入是否相同", size=16, color=ACC3, bold=True)
txt(s, 7.15, 2.18, 5.1, 3.85,
    "任务：x₁ = x₂ 时输出 1，否则 0\n"
    "（等价于 XNOR = NOT XOR）\n\n"
    "• 用同一个 h 特征构造思路：\n"
    "  OR 与 AND 组合可表示 XNOR\n"
    "• 单层仍做不到，需要隐藏层\n"
    "• 结论：表示能力取决于特征，\n"
    "  不只是权重数值",
    size=15, color=INK, spacing=5)

# 底部要点
rect(s, 0.85, 6.55, 11.6, 0.55, fill=RGBColor(0x18,0x22,0x36), line=ACC2, lw=1.0,
     shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
txt(s, 1.0, 6.60, 11.3, 0.45,
    "核心：单层 = 一个线性阈值；隐藏层 = 可组合的非线性特征块。",
    size=16, color=ACC2, bold=True, anchor=MSO_ANCHOR.MIDDLE)

notes(s, "总结回扣开场问题：一个“判断总分达标”的单元不能解决异或。\n"
         "两个理由：几何上任意直线分不开；代数上中点导致矛盾。\n"
         "两层网络通过隐藏层 h1,h2 把原始输入映射到新特征，正例在特征平面合并，输出层就能线性分开。\n"
         "迁移到 XNOR：判断两输入相同，同样不能靠单层，需要组合 OR/AND 等特征。\n"
         "最后一句点题：表示能力取决于特征，不只是权重数值。")

prs.save("deck.pptx")
print("saved deck.pptx")
