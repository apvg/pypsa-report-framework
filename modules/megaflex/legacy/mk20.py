import copy, pickle, numpy as np, pandas as pd
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE
SRC='/mnt/project-files/3 Working/Report/261130 RSA Market Study v19 DRAFT.pptx'
OUT='/mnt/project-files/3 Working/Report/261130 RSA Market Study v20 DRAFT.pptx'
G='2E5651'; TAG='ESKOM MEGAFLEX TARIFF'
p=Presentation(SRC); slides=list(p.slides); tmpl=slides[7]; lay=tmpl.slide_layout; new=[]
d=pickle.load(open('fc.pkl','rb')); RES=d['RES']; CL=d['CLOCKS']; CM=pickle.load(open('coalmc.pkl','rb'))
YEARS=list(range(2026,2051)); R=PP_ALIGN.RIGHT; L=PP_ALIGN.LEFT
f=lambda v: f'{v:,.0f}'
def base(title,msg=None):
    s=p.slides.add_slide(lay)
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    for sh in list(tmpl.shapes)[:5]: s.shapes._spTree.append(copy.deepcopy(sh._element))
    s.shapes[0].text_frame.paragraphs[0].runs[0].text=title
    s.shapes[1].text_frame.paragraphs[0].runs[0].text=TAG
    if msg:
        tb=s.shapes.add_textbox(Emu(283464),Emu(1097280),Emu(9326880),Emu(365760))
        tf=tb.text_frame; tf.word_wrap=True; tf.vertical_anchor=MSO_ANCHOR.MIDDLE
        r=tf.paragraphs[0].add_run(); r.text=msg; r.font.size=Pt(13); r.font.bold=True; r.font.color.rgb=RGBColor.from_string(G)
    new.append(s); return s
def cell(c,text,sz=9.5,bold=False,fill='FFFFFF',color=None,align=PP_ALIGN.LEFT):
    c.text=''; tf=c.text_frame; para=tf.paragraphs[0]; para.alignment=align
    lines=text.split('\n')
    for i,l in enumerate(lines):
        if i: para=tf.add_paragraph(); para.alignment=align
        r=para.add_run(); r.text=l; r.font.size=Pt(sz); r.font.bold=bold
        if color: r.font.color.rgb=RGBColor.from_string(color)
    c.fill.solid(); c.fill.fore_color.rgb=RGBColor.from_string(fill)
    c.margin_left=c.margin_right=Emu(45720); c.margin_top=c.margin_bottom=Emu(18288); c.vertical_anchor=MSO_ANCHOR.MIDDLE
def table(s,x,y,w,h,rows,widths,sz=9.5,aligns=None,boldfirst=True,band=True):
    gf=s.shapes.add_table(len(rows),len(rows[0]),Emu(x),Emu(y),Emu(w),Emu(h)); t=gf.table
    tot=sum(widths)
    for i,wd in enumerate(widths): t.columns[i].width=Emu(int(w*wd/tot))
    for ri,row in enumerate(rows):
        t.rows[ri].height=Emu(int(h/len(rows)))
        for ci,v in enumerate(row):
            al=aligns[ci] if aligns else PP_ALIGN.LEFT
            if ri==0: cell(t.cell(ri,ci),v,sz,True,G,'FFFFFF',al)
            else: cell(t.cell(ri,ci),v,sz,boldfirst and ci==0,'F2F2F2' if (band and ri%2==0) else 'FFFFFF',None,al)
    return t
def bullets(s,x,y,w,h,head,items,sz=11):
    tb=s.shapes.add_textbox(Emu(x),Emu(y),Emu(w),Emu(h)); tf=tb.text_frame; tf.word_wrap=True
    r=tf.paragraphs[0].add_run(); r.text=head; r.font.bold=True; r.font.size=Pt(12); r.font.color.rgb=RGBColor.from_string(G)
    tf.paragraphs[0].space_after=Pt(4)
    for it in items:
        para=tf.add_paragraph(); r=para.add_run(); r.text=it; r.font.size=Pt(sz); para.space_after=Pt(5)
        pPr=para._p.get_or_add_pPr(); pPr.set('marL','164592'); pPr.set('indent','-164592')
        from lxml import etree
        ns='http://schemas.openxmlformats.org/drawingml/2006/main'
        bf=etree.SubElement(pPr,'{%s}buFont'%ns); bf.set('typeface','Arial')
        bc=etree.SubElement(pPr,'{%s}buChar'%ns); bc.set('char','•')
def source(s,text,y=5980000):
    tb=s.shapes.add_textbox(Emu(283464),Emu(y),Emu(9326880),Emu(230000)); tf=tb.text_frame; tf.word_wrap=True
    r=tf.paragraphs[0].add_run(); r.text=text; r.font.size=Pt(8); r.font.italic=True; r.font.color.rgb=RGBColor.from_string('595959')


def linechart(s,x,y,w,h,title,series,cats=YEARS,ymax=None,legend=True):
    cd=CategoryChartData(); cd.categories=[str(c) for c in cats]
    for nm,vals,col,dash in series: cd.add_series(nm,[round(float(v),0) for v in vals])
    gf=s.shapes.add_chart(XL_CHART_TYPE.LINE,Emu(x),Emu(y),Emu(w),Emu(h),cd); ch=gf.chart
    ch.has_title=True; ch.chart_title.text_frame.text=title
    r=ch.chart_title.text_frame.paragraphs[0].runs[0]; r.font.size=Pt(10); r.font.bold=True
    ch.has_legend=legend
    if legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False; ch.legend.font.size=Pt(9)
    for se,(nm,vals,col,dash) in zip(ch.plots[0].series,series):
        se.smooth=False; se.format.line.color.rgb=RGBColor.from_string(col); se.format.line.width=Pt(2.25 if not dash else 1.5)
        if dash: se.format.line.dash_style=MSO_LINE.DASH
        se.marker.style=None
        from pptx.enum.chart import XL_MARKER_STYLE
        se.marker.style=XL_MARKER_STYLE.NONE
    va=ch.value_axis; va.tick_labels.font.size=Pt(9); va.tick_labels.number_format='#,##0'; va.tick_labels.number_format_is_linked=False
    va.major_gridlines.format.line.color.rgb=RGBColor.from_string('E7E6E6'); va.format.line.fill.background(); va.minimum_scale=0
    if ymax: va.maximum_scale=ymax
    ca=ch.category_axis; ca.tick_labels.font.size=Pt(9); ca.format.line.color.rgb=RGBColor.from_string('BFBFBF')
    from pptx.enum.chart import XL_TICK_LABEL_POSITION
    ca.tick_label_position=XL_TICK_LABEL_POSITION.LOW
    ca._element.append(ca._element.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/chart}tickLblSkip',{'val':'2'})) if False else None
    return ch

M=RES['Mod']; Fa=RES['Fast']; Sl=RES['Slow']
PC={'Fast':'5EAAA8','Mod':'2E5651','Slow':'F05945'}
E26={'HP':6232.3,'HS':1558.1,'HO':1038.7,'LP':2586.5,'LS':1454.3,'LO':1038.7}
RL=1.0883/1.045; CUT=0.056
# ---- A: rebalancing ----
g27=10.65*RL; g28=g27/0.3
s=base('Step 3: fixed charge rebalancing',f'From 2028/29 the capacity charge rises to about R{g28:,.0f}/kVA/month and energy rates fall 5.6% in real terms')
cd=CategoryChartData(); cd.categories=['2025/26','2026/27','2027/28','2028/29','2029/30']
cd.add_series('Generation capacity charge',[round(7.02*1.045,2),10.65,round(g27,2),round(g28,2),round(g28,2)])
gf=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Emu(274320),Emu(1536192),Emu(4023360),Emu(2743200),cd); ch=gf.chart
ch.has_title=True; ch.chart_title.text_frame.text='Generation capacity charge (R/kVA/month, 2026/27 rand)'
r_=ch.chart_title.text_frame.paragraphs[0].runs[0]; r_.font.size=Pt(10); r_.font.bold=True; ch.has_legend=False
se=ch.plots[0].series[0]; se.format.fill.solid(); se.format.fill.fore_color.rgb=RGBColor.from_string(G)
pl=ch.plots[0]; pl.gap_width=80; pl.has_data_labels=True
dl=pl.data_labels; dl.number_format='0.00'; dl.number_format_is_linked=False; dl.font.size=Pt(9); dl.position=XL_LABEL_POSITION.OUTSIDE_END
va=ch.value_axis; va.tick_labels.font.size=Pt(9); va.major_gridlines.format.line.color.rgb=RGBColor.from_string('E7E6E6'); va.format.line.fill.background(); va.minimum_scale=0; va.maximum_scale=45
ch.category_axis.tick_labels.font.size=Pt(9); ch.category_axis.format.line.color.rgb=RGBColor.from_string('BFBFBF')
rows=[['R/MWh, 2026/27 rand','NERSA baseline\n2027/28','After rebalancing\n2028/29','Change']]
for lab,k in [('Winter peak','HP'),('Winter standard','HS'),('Winter off-peak','HO'),('Summer peak','LP'),('Summer standard','LS'),('Summer off-peak','LO')]:
    a_=E26[k]*RL; rows.append([lab,f(a_),f(a_*(1-CUT)),f(-a_*CUT)])
hrs={'HP':330,'HS':843,'HO':1035,'LP':975,'LS':2496,'LO':3081}; av=sum(E26[k]*hrs[k] for k in hrs)/8760*RL
rows.append(['Flat-load average',f(av),f(av*(1-CUT)),f(-av*CUT)])
table(s,4480560,1536192,5074920,2743200,rows,[1.7,1.2,1.3,0.9],sz=9,aligns=[L,R,R,R])
dg=(g28-g27)*12/8.76
rows=[['Net effect by load factor (R/MWh)','100%','70%','40%','30%'],
      ['Higher capacity charge']+[f'+{dg/lf:,.0f}' for lf in (1,.7,.4,.3)],
      ['Lower energy rates (flat profile)']+[f'{-av*CUT:,.0f}']*4,
      ['Net change']+[f'{dg/lf-av*CUT:+,.0f}' for lf in (1,.7,.4,.3)]]
t=table(s,283464,4434840,4023360,1400000,rows,[2.4,0.8,0.8,0.8,0.8],sz=9,aligns=[L,R,R,R,R])
bullets(s,4480560,4389120,5074920,1600000,'Why and how',[
 'Eskom says fixed generation costs are more than 35% of its allowed revenue, but they are recovered almost entirely per kWh.',
 'NERSA approved a capacity charge but phased it: 20% of the Eskom proposal in 2025/26 and 30% to 2027/28.',
 'APV assumes the full proposal applies from 2028/29.',
 'High load factor customers gain. Below about a 40% load factor the customer pays more.'],sz=10)
source(s,'Supply above 132 kV. Load factor effect assumes a flat consumption profile and notified demand equal to peak demand.',y=6000000)

# ---- B: energy cost ----
s=base('Step 3: energy cost change','The carbon tax lifts coal cost from 2036. The rise in APV prices is passed into WEPS as a five-year average')
ys=YEARS
mavg=M['model']; fy=pd.Series({y:np.mean([mavg[k] for k in range(max(2027,y-4),y+1)]) if y>=2027 else np.nan for y in ys})
linechart(s,274320,1536192,5852160,3017520,'Mod: coal cost, APV price and five-year average (R/MWh)',
 [('Coal marginal cost, fleet average',[CM['Mod'][y] for y in ys],'7F7F7F',True),('APV average hourly price',mavg,'2E5651',False),('Five-year average of APV price',[fy[y] if y>=2027 else mavg[y] for y in ys],'F05945',False)])
yy=[2028,2035,2037,2039,2040,2042,2045,2050]
rows=[['Energy cost change passed into WEPS (R/MWh)']+[str(y) for y in yy]]
for sc,df in (('Fast',Fa),('Mod',M),('Slow',Sl)): rows.append([sc]+[f(df.loc[y,'level']-df.loc[y,'ereg']) for y in yy])
table(s,320040,4663440,9235440,1000000,rows,[3.2]+[1]*8,sz=9,aligns=[L]+[R]*8)
bullets(s,6217920,1621013,3383280,3000000,'How the driver works',[
 f'Coal marginal cost in the model rises from R{CM["Mod"][2035]:,.0f}/MWh in 2035 to R{CM["Mod"][2040]:,.0f}/MWh in 2040. This is the carbon tax assumption.',
 f'APV prices rise by less, from R{mavg[2035]:,.0f} to R{mavg[2040]:,.0f}/MWh, because wind, solar and batteries set the price in more hours.',
 'WEPS moves by the rand rise in the five-year average since 2027. Eskom recovers cost changes over several years, not in one step.',
 'A fall in the average is not passed through.',
 'Before 2036 there is almost no change, because APV prices are flat.'],sz=10)
source(s,'Real rand. The 2026 price includes winter scarcity hours and is left out of the average. Coal cost is the energy-weighted marginal cost of the coal fleet in the Mod pathway.',y=5990000)

# ---- retitle and reorder ----
def settitle(i,t): slides[i-1].shapes[0].text_frame.paragraphs[0].runs[0].text=t
settitle(62,'Step 1: Megaflex today, energy and fixed charges')
settitle(63,'Step 1: Megaflex today, time-of-use periods')
settitle(64,'Step 2: NERSA decisions to 2027/28')
settitle(65,'Step 2: Megaflex after NERSA\'s decisions')
settitle(68,'Step 3: time-of-use reviews')
settitle(69,'Step 3: rates at each review (Mod)')
settitle(67,'WEPS forecast: APV assumptions combined')
lst=p.slides._sldIdLst; ids=list(lst); n=len(ids)
A,B=ids[-2],ids[-1]
sec=ids[60:71]   # slides 61..71
order=[sec[0],sec[5],sec[1],sec[2],sec[3],sec[4],A,sec[7],B,sec[8],sec[6],sec[9],sec[10]]
rest_before=ids[:60]; rest_after=ids[71:-2]
for el in ids: lst.remove(el)
for el in rest_before+order+rest_after: lst.append(el)
p.save(OUT); print('saved',len(p.slides))
