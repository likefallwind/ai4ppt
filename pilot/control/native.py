"""Handwritten four-page library control. Coordinates in inches."""
import json
from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches as I, Pt

deck = Presentation()
deck.slide_width, deck.slide_height = I(40/3), I(7.5)
ink, teal, red, light = '122647','00766B','AE4023','E5F4F0'
rgb = RGBColor.from_string
font = 'Noto Sans CJK SC'
content = json.loads(Path(__file__).with_name('content.json').read_text())

def label(shape, text, size, color, bold=False, left=False):
    frame = shape.text_frame
    frame.margin_top = frame.margin_bottom = frame.margin_left = frame.margin_right = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.word_wrap = False
    p = frame.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.LEFT if left else PP_ALIGN.CENTER
    p.font.name, p.font.size, p.font.bold = font, Pt(size), bold
    p.font.color.rgb = rgb(color)

def box(x,y,w,h,text,size,color=ink,fill=None,left=False,parent=None):
    shapes = parent if parent is not None else slide.shapes
    coords = I(x), I(y), I(w), I(h)
    if fill:
        shape = shapes.add_shape(MSO_SHAPE.RECTANGLE,*coords)
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
        shape.line.fill.background()
    else:
        shape = shapes.add_textbox(*coords)
    label(shape,text,size,color,True,left)
    return shape

def line(x,y,u,v,color,arrow=False):
    edge = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x),I(y),I(u),I(v))
    edge.line.color.rgb, edge.line.width = rgb(color), Pt(2.5)
    if arrow:
        end = OxmlElement('a:tailEnd')
        end.set('type','triangle')
        edge.line._get_or_add_ln().append(end)
    return edge

def page(i):
    global slide
    title, subtitle, note = content[i-1]
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.notes_slide.notes_text_frame.text = note
    box(.8,.42,12,.38,f'XOR   /   0{i}      {subtitle}',15,teal,left=True)
    box(.8,.93,12,.74,title,31,left=True)

page(1)
table = slide.shapes.add_table(5,3,I(1.5),I(2.2),I(10.33),I(4.5)).table
for i,row in enumerate([['x₁','x₂','XOR'],'000','011','101','110']):
    for j,val in enumerate(row):
        cell = table.cell(i,j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(ink if not i else light if j==2 else 'F2F5F9')
        label(cell,val,24,'FFFFFF' if not i else teal if j==2 else ink,True)

page(2)
line(2,6,5,3,red)
line(2,3,5,6,teal)
for x,y,t,c in [(2,6,'00',red),(5,3,'11',red),(2,3,'01',teal),(5,6,'10',teal)]:
    box(x-.4,y-.32,.8,.64,t,20,'FFFFFF',c)
box(2.35,4.25,2.3,.5,'(0.5, 0.5)',17,'FFFFFF',ink)
for i,(t,c) in enumerate([('得分 = w₁x₁ + w₂x₂ + b',ink),('中点得分等于两端得分的平均值',ink),('01 和 10 均为正例，均值 ≥ 0',teal),('00 和 11 均为负例，均值 < 0',red),('同一点无法同时满足，两类线性不可分',ink)]):
    box(6.35,2.35+i*.88,6.8,.63,t,20,c,left=True)

page(3)
for y in (2.95,5.55):
    for z in (2.95,5.55):
        line(2.5,y,4.85,z,ink,True)
    line(8.1,y,10,4.25,ink,True)
for i,y in enumerate((2.95,5.55)):
    box(1,y-.48,1.5,.96,['x₁','x₂'][i],25,'FFFFFF',ink)
    group = slide.shapes.add_group_shape()
    box(4.85,y-.65,3.25,.65,['h₁   至少一个','h₂   两个都是'][i],18,'FFFFFF',teal,parent=group.shapes)
    box(4.85,y,3.25,.65,'x₁ + x₂ ≥ '+str(i+1),20,teal,light,parent=group.shapes)
box(10,3.75,2.65,1,'h₁ − h₂ ≥ 1',20,'FFFFFF',ink)
box(.85,6.55,11,.5,'每个单元在条件成立时输出 1，否则输出 0。',16,teal,left=True)

page(4)
data = CategoryChartData()
data.categories = ['恒预测 0','单层 OR','两层网络']
data.add_series('正确率',[.5,.75,1.0],'0%')
chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,I(1),I(2.1),I(11.25),I(4.8),data).chart
chart.font.name, chart.font.size = font, Pt(18)
chart.has_legend = False
chart.value_axis.minimum_scale, chart.value_axis.maximum_scale = 0,1
chart.value_axis.major_unit = .25
chart.value_axis.tick_labels.number_format = '0%'
chart.series[0].format.fill.solid()
chart.series[0].format.fill.fore_color.rgb = rgb(teal)
plot = chart.plots[0]
plot.has_data_labels = True
plot.data_labels.position = XL_LABEL_POSITION.INSIDE_END
plot.data_labels.number_format = '0%'
plot.data_labels.font.color.rgb = rgb('FFFFFF')
deck.save('deck.pptx')
