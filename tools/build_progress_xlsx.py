"""Builds the CLF-C02 progress workbook (dashboard, topics, daily log, practice exams).

Usage: python build_progress_xlsx.py [data.json] [output.xlsx]
data.json holds {"topics": {"1.1": [right_on_first_try, cards_seen, total_cards], ...}},
exported from the Cloud Gallery progress database. Requires openpyxl.
"""
import sys
import json
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Side
from openpyxl.formatting.rule import DataBarRule,CellIsRule
from openpyxl.chart import BarChart,LineChart,Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.workbook.properties import CalcProperties
D=json.load(open(sys.argv[1] if len(sys.argv)>1 else 'xl_data.json'))
BLUE='2A78D6';F='Arial'
f=lambda **k:Font(name=F,**k)
inp=f(color='0000FF');bold=f(bold=True);hdr=f(bold=True,color='FFFFFF');title=f(bold=True,size=16);muted=f(color='666666',italic=True,size=9)
hfill=PatternFill('solid',fgColor='1F3A5F')
def bar(ws,rng):ws.conditional_formatting.add(rng,DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color=BLUE,showValue=True))
def head(ws,r,cols):
    for i,t in enumerate(cols,1):
        c=ws.cell(r,i,t);c.font=hdr;c.fill=hfill;c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
TOP={"1.1":"Cloud benefits","1.2":"Well-Architected","1.3":"Migration","1.4":"Cloud economics","2.1":"Shared responsibility","2.2":"Governance & compliance","2.3":"Access management","2.4":"Security services","3.1":"Deploy & connect","3.2":"Global infrastructure","3.3":"Compute","3.4":"Databases","3.5":"Networking","3.6":"Storage","3.7":"AI/ML & analytics","3.8":"Other services","4.1":"Pricing models","4.2":"Billing tools","4.3":"Support plans"}
red=Font(name=F,color='C0392B',bold=True)
wb=Workbook()
tp=wb.active;tp.title='Topics'
tp['A1']='Topics: first-try accuracy and coverage';tp['A1'].font=title
tp['A2']='Blue numbers come from Cloud Gallery (pulled 2026-10-05). Update them from the game and the bars and totals recalculate.';tp['A2'].font=muted
head(tp,4,['Task','Topic','Domain','Right on first try','Cards seen','Total cards','Accuracy','Coverage'])
r=5
for t,(ok,seen,tot) in D['topics'].items():
    tp.cell(r,1,t).font=f();tp.cell(r,2,TOP[t]).font=f();tp.cell(r,3,int(t[0])).font=f()
    for col,v in ((4,ok),(5,seen),(6,tot)):tp.cell(r,col,v).font=inp
    tp.cell(r,7,f'=IFERROR(D{r}/E{r},0)').font=f();tp.cell(r,8,f'=IFERROR(E{r}/F{r},0)').font=f()
    for col in (7,8):tp.cell(r,col).number_format='0%'
    r+=1
last=r-1
bar(tp,f'G5:G{last}');bar(tp,f'H5:H{last}')
tp.conditional_formatting.add(f'G5:G{last}',CellIsRule(operator='lessThan',formula=['0.7'],font=red))
tp[f'A{last+2}']='Red accuracy = below the 70% pass line. Accuracy counts only your first answer to each card each day.';tp[f'A{last+2}'].font=muted
for col,w in zip('ABCDEFGH',[8,26,9,14,12,12,16,16]):tp.column_dimensions[col].width=w
tp.freeze_panes='A5';tp.row_dimensions[4].height=30

ws=wb.create_sheet('Dashboard',0)
ws['A1']='CLF-C02 Exam Progress';ws['A1'].font=title
ws['A2']='Data from Cloud Gallery, pulled 2026-10-05. Blue numbers are inputs; everything else is calculated.';ws['A2'].font=muted
head(ws,4,['Domain','Exam weight','Right on first try','Cards seen','Total cards','Accuracy','Coverage'])
doms=[(1,'Cloud Concepts',0.24),(2,'Security & Compliance',0.30),(3,'Technology & Services',0.34),(4,'Billing & Support',0.12)]
for i,(k,n,w) in enumerate(doms):
    r=5+i
    ws.cell(r,1,n).font=f();c=ws.cell(r,2,w);c.font=inp;c.number_format='0%'
    for col,src in ((3,'D'),(4,'E'),(5,'F')):
        ws.cell(r,col,f'=SUMIF(Topics!$C$5:$C${last},{k},Topics!${src}$5:${src}${last})').font=f(color='008000')
    ws.cell(r,6,f'=IFERROR(C{r}/D{r},0)').font=f();ws.cell(r,7,f'=IFERROR(D{r}/E{r},0)').font=f()
    for col in (6,7):ws.cell(r,col).number_format='0%'
ws['B4'].comment=Comment('Official CLF-C02 exam guide domain weights: 24 / 30 / 34 / 12.','Claude')
ws['A9']='Total';ws['A9'].font=bold
for col in 'CDE':ws[f'{col}9']=f'=SUM({col}5:{col}8)';ws[f'{col}9'].font=bold
bar(ws,'F5:F8');bar(ws,'G5:G8')
ws.conditional_formatting.add('F5:F8',CellIsRule(operator='lessThan',formula=['0.7'],font=red))
head(ws,11,['Book-the-exam checklist','Current','Target','Status','Progress to target'])
checks=[('Game first-try score','=SUMPRODUCT(B5:B8,F5:F8)/SUM(B5:B8)',0.8),('In-game Mock exam','=0',0.8),('Share of cards seen','=D9/E9',0.9),("Outside practice exam","='Practice exams'!C5",0.8)]
for i,(n,formula,tgt) in enumerate(checks):
    r=12+i
    ws.cell(r,1,n).font=bold;c=ws.cell(r,2,formula);c.font=f() if i in (0,2) else (inp if i==1 else f(color='008000'));c.number_format='0%'
    if i==1:ws.cell(r,2).value=0;ws.cell(r,2).comment=Comment('Type your latest in-game Mock exam score here, for example 0.82 for 82%.','Claude')
    t=ws.cell(r,3,tgt);t.font=inp;t.number_format='0%'
    ws.cell(r,4,f'=IF(B{r}>=C{r},"Done","Not yet")').font=bold
    p=ws.cell(r,5,f'=IFERROR(MIN(1,B{r}/C{r}),0)');p.font=f();p.number_format='0%'
bar(ws,'E12:E15')
ws.conditional_formatting.add('D12:D15',CellIsRule(operator='equal',formula=['"Done"'],font=Font(name=F,color='1E7F55',bold=True)))
ws['A17']='Book the exam only when all four say Done. The game score runs high because you see the same cards repeatedly, so the outside exam matters most. The pass line on the real exam is about 70% (700 out of 1000).';ws['A17'].font=muted
ws['A18']='The practice-exam row reads the newest entry on the Practice exams tab (cell C5). Add your day-5 Mock exam score there.';ws['A18'].font=muted

for col,w in zip('ABCDEFG',[30,13,16,12,16,16,16]):ws.column_dimensions[col].width=w
ws.row_dimensions[4].height=30;ws.row_dimensions[11].height=30

lg=wb.create_sheet('Daily log')
lg['A1']='Predicted score over time';lg['A1'].font=title
lg['A2']='Add a row after each study session (blue cells: date, checkpoint, predicted score, cards seen, short chart label). Copy the Pass line and Target formulas down, then extend the chart range.';lg['A2'].font=muted
head(lg,4,['Date','Checkpoint','Game first-try score','Cards seen','Pass line (70%)','Your target (80%)','Chart label'])
log=[('2026-09-27','Day 2, before break',0.69,95,'Day 2 AM'),('2026-09-27','Day 2, after break',0.75,123,'Day 2 PM'),('2026-09-28','Day 3, morning Quick matches',0.79,135,'Day 3 #1'),('2026-09-28','Day 3, Pricing + Governance',0.80,135,'Day 3 #2'),('2026-09-28','Day 3, Storage + AI/ML',0.83,147,'Day 3 #3'),('2026-09-28','Day 3, end of session',0.84,154,'Day 3 #4'),('2026-09-29','Day 4, cold Quick matches',0.88,154,'Day 4 #1'),('2026-09-29','Day 4, Databases + Governance + Pricing',0.92,154,'Day 4 #2'),('2026-10-05','Back from trip: v2 game (197 cards) + first Choose-TWO drill',0.90,171,'Oct 5')]
for i,(dt,cp,p,seen,lab) in enumerate(log):
    r=5+i
    lg.cell(r,1,dt).font=inp;lg.cell(r,2,cp).font=inp
    c=lg.cell(r,3,p);c.font=inp;c.number_format='0%';lg.cell(r,4,seen).font=inp
    for col,v in ((5,'=0.7'),(6,'=0.8')):x=lg.cell(r,col,v);x.font=f(color='666666');x.number_format='0%'
    lg.cell(r,7,lab).font=inp
lend=4+len(log)
lg[f'A{lend+2}']='Predicted-score tracking began 2026-09-27, when the game switched to first-try accuracy. Your first official practice set (2026-09-26) was 50%; see Practice exams.';lg[f'A{lend+2}'].font=muted
from openpyxl.chart.layout import Layout,ManualLayout
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph,ParagraphProperties,CharacterProperties,Font as DFont
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
def txt(sz,b=False,color='3A3F47'):
    cp=CharacterProperties(sz=sz*100,b=b,solidFill=color,latin=DFont(typeface='Arial'))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp),endParaRPr=cp)])
def line_chart():
    ch=LineChart();ch.title='Game first-try score (outside practice exam: 45% on Oct 1)';ch.style=2;ch.height=11;ch.width=24
    for col in (3,5,6):ch.add_data(Reference(lg,min_col=col,min_row=4,max_row=lend),titles_from_data=True)
    ch.set_categories(Reference(lg,min_col=7,min_row=5,max_row=lend))
    ch.y_axis.scaling.min=0.6;ch.y_axis.scaling.max=1.0;ch.y_axis.majorUnit=0.05;ch.y_axis.number_format='0%'
    ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=LineProperties(solidFill='E3E6EA'))
    ch.y_axis.txPr=txt(10);ch.x_axis.txPr=txt(10)
    ch.x_axis.delete=False;ch.y_axis.delete=False
    ch.legend.position='r';ch.legend.overlay=False;ch.legend.txPr=txt(11)
    ch.legend.layout=Layout(manualLayout=ManualLayout(xMode='edge',yMode='edge',x=0.77,y=0.35,w=0.22,h=0.32))
    ch.plot_area.layout=Layout(manualLayout=ManualLayout(layoutTarget='inner',xMode='edge',yMode='edge',x=0.07,y=0.14,w=0.66,h=0.68))
    ch.x_axis.tickLblSkip=1
    s0,s1,s2=ch.series
    s0.graphicalProperties.line.solidFill=BLUE;s0.graphicalProperties.line.width=38100
    s0.marker.symbol='circle';s0.marker.size=9;s0.marker.graphicalProperties=GraphicalProperties(solidFill=BLUE,ln=LineProperties(solidFill='FFFFFF',w=19050))
    s0.dLbls=DataLabelList();s0.dLbls.showVal=True;s0.dLbls.showSerName=False;s0.dLbls.showCatName=False;s0.dLbls.showLegendKey=False
    s0.dLbls.numFmt='0%';s0.dLbls.position='t';s0.dLbls.txPr=txt(12,True,'1F3A5F')
    s1.graphicalProperties.line.solidFill='C0392B';s1.graphicalProperties.line.width=19050;s1.graphicalProperties.line.dashStyle='dash';s1.marker.symbol='none'
    s2.graphicalProperties.line.solidFill='1E7F55';s2.graphicalProperties.line.width=19050;s2.graphicalProperties.line.dashStyle='dash';s2.marker.symbol='none'
    for x in (s0,s1,s2):x.smooth=False
    return ch
lg.add_chart(line_chart(),'I4')
ws.add_chart(line_chart(),'I4')
for col,w in zip('ABCDEFG',[12,32,16,18,13,15,12]):lg.column_dimensions[col].width=w
lg.row_dimensions[4].height=30

pe=wb.create_sheet('Practice exams')
pe['A1']='Practice exams';pe['A1'].font=title
pe['A2']='Newest result goes in row 5 (insert a row above it). The Dashboard checklist reads cell C5.';pe['A2'].font=muted
head(pe,4,['Date','Source','Score','Questions'])
rows=[('2026-10-01','Official Skill Builder practice question set (retake; reviewed afterward)',0.45,20),('2026-09-26','Official Skill Builder practice question set (taken cold)',0.5,20)]
for i,(dt,src,sc,q) in enumerate(rows):
    r=5+i
    for col,v in ((1,dt),(2,src),(3,sc),(4,q)):x=pe.cell(r,col,v);x.font=inp
    pe.cell(r,3).number_format='0%'
pe['A8']='Next outside check: a fresh exam you have not reviewed (for example Tutorials Dojo). Target 80% or higher.';pe['A8'].font=muted
for col,w in zip('ABCD',[12,52,10,11]):pe.column_dimensions[col].width=w
wb.calculation=CalcProperties(fullCalcOnLoad=True)
out=sys.argv[2] if len(sys.argv)>2 else 'CLF-C02 Progress.xlsx'
wb.save(out);print('saved',out)
