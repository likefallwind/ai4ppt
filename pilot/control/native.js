// Handwritten four-page library control, matching native.py.
const pptxgen = require('pptxgenjs')
const deck = new pptxgen()
deck.layout = 'LAYOUT_WIDE'
const content = require('./content.json')
const ink='122647', teal='00766B', red='AE4023', light='E5F4F0', fontFace='Noto Sans CJK SC'
let slide
function box(x,y,w,h,text,fontSize,color=ink,fill,left=false) {
  slide.addText(text,{x,y,w,h,fontFace,fontSize,color,fill:fill?{color:fill}:undefined,
    align:left?'left':'center',valign:'middle',margin:0,bold:true,wrap:false})
}
function line(x,y,u,v,color,arrow=false) {
  slide.addShape(deck.ShapeType.line,{x,y:Math.min(y,v),w:u-x,h:Math.abs(v-y),flipV:y>v,
    line:{color,width:2.5,endArrowType:arrow?'triangle':'none'}})
}
function page(i) {
  const [title,subtitle,note]=content[i-1]
  slide=deck.addSlide()
  slide.addNotes(note)
  box(.8,.42,12,.38,'XOR   /   0'+i+'      '+subtitle,15,teal,null,true)
  box(.8,.93,12,.74,title,31,ink,null,true)
}
page(1)
const rows=[['x₁','x₂','XOR'],'000','011','101','110'].map((row,i)=>
  [...row].map((text,j)=>({text,options:{fill:!i?ink:j===2?light:'F2F5F9',color:!i?'FFFFFF':j===2?teal:ink}})))
slide.addTable(rows,{x:1.5,y:2.2,w:10.33,h:4.5,rowH:.9,fontFace,fontSize:24,bold:true,
  align:'center',valign:'middle',border:{color:'FFFFFF',pt:1},autoPage:false})
page(2)
line(2,6,5,3,red)
line(2,3,5,6,teal)
for (const [x,y,t,c] of [[2,6,'00',red],[5,3,'11',red],[2,3,'01',teal],[5,6,'10',teal]])
  box(x-.4,y-.32,.8,.64,t,20,'FFFFFF',c)
box(2.35,4.25,2.3,.5,'(0.5, 0.5)',17,'FFFFFF',ink)
const proof=[['得分 = w₁x₁ + w₂x₂ + b',ink],['中点得分等于两端得分的平均值',ink],
  ['01 和 10 均为正例，均值 ≥ 0',teal],['00 和 11 均为负例，均值 < 0',red],
  ['同一点无法同时满足，两类线性不可分',ink]]
proof.forEach(([t,c],i)=>box(6.35,2.35+i*.88,6.8,.63,t,20,c,null,true))
page(3)
for (const y of [2.95,5.55]) {
  for (const z of [2.95,5.55]) line(2.5,y,4.85,z,ink,true)
  line(8.1,y,10,4.25,ink,true)
}
for (const [i,y] of [2.95,5.55].entries()) {
  box(1,y-.48,1.5,.96,['x₁','x₂'][i],25,'FFFFFF',ink)
  box(4.85,y-.65,3.25,.65,['h₁   至少一个','h₂   两个都是'][i],18,'FFFFFF',teal)
  box(4.85,y,3.25,.65,'x₁ + x₂ ≥ '+(i+1),20,teal,light)
}
box(10,3.75,2.65,1,'h₁ − h₂ ≥ 1',20,'FFFFFF',ink)
box(.85,6.55,11,.5,'每个单元在条件成立时输出 1，否则输出 0。',16,teal,null,true)
page(4)
slide.addChart(deck.ChartType.bar,[{name:'正确率',labels:['恒预测 0','单层 OR','两层网络'],values:[.5,.75,1]}],
  {x:1,y:2.1,w:11.25,h:4.8,barDir:'col',chartColors:[teal],showLegend:false,
   valAxisMinVal:0,valAxisMaxVal:1,valAxisMajorUnit:.25,valAxisLabelFormatCode:'0%',
   catAxisLabelFontFace:fontFace,catAxisLabelFontSize:18,valAxisLabelFontSize:18,
   showValue:true,dataLabelPosition:'inEnd',dataLabelFormatCode:'0%',dataLabelColor:'FFFFFF',dataLabelFormatBold:true,dataLabelFormatFontSize:18})
deck.writeFile({fileName:'deck.pptx'})
