import copy, pickle
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE
SRC='/mnt/project-files/3 Working/Report/261127 RSA Market Study v15 DRAFT.pptx'
OUT='/tmp/claude-0/-home-user/1d8ef42e-7a7c-535b-8f36-b8bab2b8e808/scratchpad/t16.pptx'
G='2E5651'; TAG='ESKOM MEGAFLEX TARIFF'
p=Presentation(SRC)
slides=list(p.slides); tmpl=slides[7]; lay=tmpl.slide_layout
INS=64; new=[]
d=pickle.load(open('fc.pkl','rb')); RES=d['RES']; CL=d['CLOCKS']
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

# ---- NERSA baseline ----
e26={'HP':6232.3,'HS':1558.1,'HO':1038.7,'LP':2586.5,'LS':1454.3,'LO':1038.7}
e25={'HP':5771.3,'HS':1442.8,'HO':961.9,'LP':2395.2,'LS':1346.7,'LO':961.9}
hrs={'HP':330,'HS':843,'HO':1035,'LP':975,'LS':2496,'LO':3081}
avg=lambda e: sum(e[k]*hrs[k] for k in hrs)/8760
N=1.0883; RL=N/1.045
e27={k:v*N for k,v in e26.items()}
s=base('Megaflex after NERSA\'s decisions: the baseline',f'NERSA\'s decisions take the flat-load energy charge to R{avg(e27):,.0f}/MWh in 2027/28, which is R{avg(e26)*RL:,.0f}/MWh in 2026/27 rand')
cd=CategoryChartData(); cd.categories=['2025/26','2026/27','2027/28']
cd.add_series('Energy charge for a flat load (R/MWh, nominal)',[avg(e25),avg(e26),avg(e27)])
gf=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Emu(274320),Emu(1536192),Emu(3383280),Emu(2651760),cd); ch=gf.chart
ch.has_title=True; ch.chart_title.text_frame.text='Energy charge for a flat load (R/MWh, nominal)'
r_=ch.chart_title.text_frame.paragraphs[0].runs[0]; r_.font.size=Pt(10); r_.font.bold=True
ch.has_legend=False
se=ch.plots[0].series[0]; se.format.fill.solid(); se.format.fill.fore_color.rgb=RGBColor.from_string(G)
pl=ch.plots[0]; pl.gap_width=80; pl.has_data_labels=True
dl=pl.data_labels; dl.number_format='#,##0'; dl.number_format_is_linked=False; dl.font.size=Pt(9); dl.position=XL_LABEL_POSITION.OUTSIDE_END
va=ch.value_axis; va.tick_labels.font.size=Pt(9); va.tick_labels.number_format='#,##0'; va.tick_labels.number_format_is_linked=False
va.major_gridlines.format.line.color.rgb=RGBColor.from_string('E7E6E6'); va.format.line.fill.background(); va.minimum_scale=0; va.maximum_scale=2000
ch.category_axis.tick_labels.font.size=Pt(9); ch.category_axis.format.line.color.rgb=RGBColor.from_string('BFBFBF')
rows=[['Charge','Unit','2025/26','2026/27','2027/28','2027/28 in\n2026/27 rand']]
for lab,k in [('Energy: winter peak','HP'),('Energy: winter standard','HS'),('Energy: winter off-peak','HO'),('Energy: summer peak','LP'),('Energy: summer standard','LS'),('Energy: summer off-peak','LO')]:
    rows.append([lab,'R/MWh',f(e25[k]),f(e26[k]),f(e27[k]),f(e26[k]*RL)])
rows.append(['Energy: flat-load average','R/MWh',f(avg(e25)),f(avg(e26)),f(avg(e27)),f(avg(e26)*RL)])
rows.append(['Legacy charge','R/MWh',f(192.1),f(208.9),f(208.9*N),f(208.9*RL)])
rows.append(['Generation capacity charge','R/kVA/month','7.02','10.65',f'{10.65*N:.2f}',f'{10.65*RL:.2f}'])
rows.append(['Share of Eskom capacity charge proposal','%','20%','30%','30%','30%'])
rows.append(['NERSA average increase','%','12.74%','8.76%','8.83%','4.1% real'])
table(s,3794760,1536192,5760720,4300000,rows,[2.5,1.0,0.8,0.8,0.8,1.0],sz=9,aligns=[L,L,R,R,R,R])
bullets(s,283464,4279392,3429000,1600000,'What NERSA has decided',[
 'Increase of 8.83% on all charges from 1 April 2027.',
 'Time-of-use periods and ratios stay as approved in 2025.',
 'The capacity charge stays at 30% of the Eskom proposal.',
 'Nothing is decided beyond March 2028. The baseline holds the 2027/28 tariff flat in real terms.'],sz=10)
source(s,'Megaflex, non-local authority, above 132 kV, excluding VAT. 2027/28 rates apply the approved 8.83% to the 2026/27 rates; Eskom has not yet published them. Real values use inflation of 4.5%.',y=5990000)

# ---- method ----
s=base('Megaflex forecast: method','The forecast starts from today\'s tariff, applies NERSA\'s approved increases, then adds APV\'s assumptions')
rows=[['Step','What is applied','Basis'],
 ['1. Starting point','Actual 2026/27 Megaflex rates for supply above 132 kV.','Eskom tariff booklet 2026/27.'],
 ['2. NERSA-approved increases','2027/28: 8.83% on all charges, about 4% above inflation of 4.5%. Time-of-use periods, ratios and the capacity charge share stay as approved. This is the NERSA baseline, held flat in real terms.','NERSA revenue decision and the R54 billion correction. Nothing is decided after March 2028.'],
 ['3. APV assumptions',"Applied on top of the NERSA baseline, in the four rows below. No further real increase is assumed.",'Same drivers as APV\'s earlier WEPS forecasts.'],
 ['  Fixed charge rebalancing','2028/29: the generation capacity charge rises from 30% to 100% of the Eskom proposal, from about R11 to R37/kVA/month. Energy rates are cut 5.6% in real terms.','Eskom Retail Tariff Plan proposal. Timing is an APV assumption.'],
 ['  Time-of-use reviews','New period definitions in 2030, 2035 and 2040. Hours are ranked on APV prices for the three years before each review, keeping today\'s number of peak, standard and off-peak hours.','APV hourly prices, Mod pathway. Definitions are held after 2040.'],
 ['  Energy cost change','The average energy rate moves by the rand rise in the five-year average of the APV hourly price since 2027. Decreases are not passed through.','APV hourly prices, by pathway. The five-year average reflects how Eskom recovers cost changes over several years.'],
 ['  Rates at each review','Each of the six rates moves by the rand change in the APV price for its period, and all six are scaled to the level. Between reviews all six move by the same percentage.','NERSA applies annual increases evenly across rates.'],
 ['Other charges','Legacy charge, subsidies and network charges are flat in real terms after 2027/28.','Not driven by energy cost.']]
t=table(s,320040,1508760,9235440,4389120,rows,[1.9,4.5,2.9],sz=9,band=False)
for ri in (4,5,6,7):
    for ci in range(3):
        c=t.cell(ri,ci); c.fill.solid(); c.fill.fore_color.rgb=RGBColor.from_string('F2F2F2')
        if ci==0:
            for para in c.text_frame.paragraphs:
                for r in para.runs: r.font.bold=False
source(s,'All values in real 2026/27 rand. Tariff years run from 1 April and are matched to the model year in which they start.',y=5980000)

# ---- clock ----
s=base('Time-of-use periods at each review','Midday becomes off-peak from 2030 and night becomes standard, while the peak moves to the evening only')
colr={'P':'F05945','S':'F2C94C','O':'5EAAA8'}
X,Y,W=320040,1508760,9235440; LW=1920240; cw=(W-LW)//24
names=[(0,'Today'),(2030,'From 2030'),(2035,'From 2035'),(2040,'From 2040')]
gf=s.shapes.add_table(10,25,Emu(X),Emu(Y),Emu(LW+cw*24),Emu(3200400)); t=gf.table
t.columns[0].width=Emu(LW)
for i in range(24): t.columns[i+1].width=Emu(cw)
ri=0
for sea,lab in (('H','Weekday, high demand season'),('L','Weekday, low demand season')):
    cell(t.cell(ri,0),lab,9,True,G,'FFFFFF')
    for h in range(24): cell(t.cell(ri,h+1),f'{h:02d}',8,True,G,'FFFFFF',PP_ALIGN.CENTER)
    ri+=1
    for Rv,nm in names:
        cell(t.cell(ri,0),nm,9,True)
        for h,c_ in enumerate(CL[Rv][(sea,'wd')]): cell(t.cell(ri,h+1),c_,8,True,colr[c_],'FFFFFF' if c_!='S' else '404040',PP_ALIGN.CENTER)
        ri+=1
for r in t.rows: r.height=Emu(320040)
lx=X
for lab,k in [('P  Peak','P'),('S  Standard','S'),('O  Off-peak','O')]:
    b=s.shapes.add_shape(1,Emu(lx),Emu(4800600),Emu(1280160),Emu(228600)); b.fill.solid(); b.fill.fore_color.rgb=RGBColor.from_string(colr[k]); b.line.fill.background()
    tf=b.text_frame; tf.margin_top=tf.margin_bottom=0; r=tf.paragraphs[0].add_run(); r.text=lab; r.font.size=Pt(9); r.font.bold=True; r.font.color.rgb=RGBColor.from_string('FFFFFF' if k!='S' else '404040')
    lx+=1371600
bullets(s,4572000,4754880,4983480,1200000,'Reading the strips',[
 'Each review ranks the 24 hours on Mod prices for the three years before it. Fast and Slow give almost the same ranking.',
 'The hour count is unchanged: 5 peak, 11 standard and 8 off-peak hours on a weekday.',
 'Saturdays and Sundays follow the same rule and move their standard hours to the evening.'],sz=10)
source(s,'Hour shown is the hour starting. Definitions are held after 2040, when prices outside the midday hours are close to each other.',y=6000000)

# ---- Mod rates ----
s=base('Mod: WEPS energy rates','Rates are flat in real terms to 2036, then rise gradually with energy cost')
linechart(s,274320,1508760,4617720,3017520,'High demand season (R/MWh)',[('Peak',M['HP'],'F05945',False),('Standard',M['HS'],'E0A800',False),('Off-peak',M['HO'],'5EAAA8',False)],ymax=8000)
linechart(s,5010912,1508760,4617720,3017520,'Low demand season (R/MWh)',[('Peak',M['LP'],'F05945',False),('Standard',M['LS'],'E0A800',False),('Off-peak',M['LO'],'5EAAA8',False)],ymax=8000)
ys=[2026,2028,2030,2035,2040,2045,2050]
rows=[['R/MWh, real 2026/27']+[str(y) for y in ys]]
for k,lab in [('HP','High season peak'),('HS','High season standard'),('HO','High season off-peak'),('LP','Low season peak'),('LS','Low season standard'),('LO','Low season off-peak'),('flat','Average for a flat load')]:
    rows.append([lab]+[f(M.loc[y,k]) for y in ys])
table(s,320040,4572000,9235440,1380000,rows,[2.4]+[1]*7,sz=8,aligns=[L]+[R]*7)
source(s,'Period definitions change in 2030, 2035 and 2040, so a rate after a review applies to different hours than before it.',y=5990000)

# ---- pathways ----
s=base('WEPS energy charge by pathway',f'For a flat load the energy charge stays near R{M.loc[2035,"flat"]:,.0f}/MWh to 2036 and reaches R{Fa.loc[2050,"flat"]:,.0f} to R{Sl.loc[2050,"flat"]:,.0f}/MWh by 2050')
linechart(s,274320,1536192,6309360,4410717,'WEPS energy charge for a flat load and model average price (R/MWh)',
 [('WEPS: Fast',Fa['flat'],PC['Fast'],False),('WEPS: Mod',M['flat'],PC['Mod'],False),('WEPS: Slow',Sl['flat'],PC['Slow'],False),
  ('Model price: Fast',Fa['model'],PC['Fast'],True),('Model price: Mod',M['model'],PC['Mod'],True),('Model price: Slow',Sl['model'],PC['Slow'],True)])
bullets(s,6675120,1621013,2926080,4241074,'Reading the chart',[
 f'2026/27: R{M.loc[2026,"flat"]:,.0f}/MWh. 2027/28: R{M.loc[2027,"flat"]:,.0f}/MWh after the approved increase.',
 f'2028/29: about R{M.loc[2028,"flat"]:,.0f}/MWh as cost moves into the capacity charge.',
 f'2035: R{Fa.loc[2035,"flat"]:,.0f}, R{M.loc[2035,"flat"]:,.0f} and R{Sl.loc[2035,"flat"]:,.0f}/MWh in Fast, Mod and Slow.',
 f'2040: R{Fa.loc[2040,"flat"]:,.0f}, R{M.loc[2040,"flat"]:,.0f} and R{Sl.loc[2040,"flat"]:,.0f}/MWh. 2050: R{Fa.loc[2050,"flat"]:,.0f}, R{M.loc[2050,"flat"]:,.0f} and R{Sl.loc[2050,"flat"]:,.0f}/MWh.',
 'Megaflex stays well above the model price by design: the tariff recovers Eskom costs that the marginal price does not.',
 'The legacy charge of about R217/MWh and the subsidies are on top of these rates.'],sz=10.5)
source(s,'Real 2026/27 rand. Model price is the simple average of hourly prices. The energy cost change uses the five-year average of the model price, and decreases are not passed through.',y=5990000)

# ---- solar / wind ----
s=base('WEPS energy charge offset by solar and wind','Solar output offsets about 25% less Megaflex energy charge after the 2030 and 2035 reviews, and wind keeps its value')
linechart(s,274320,1536192,5303520,3200400,'Mod: WEPS energy charge by profile (R/MWh)',
 [('Flat load',M['flat'],'2E5651',False),('Weighted by solar output',M['pv'],'E0A800',False),('Weighted by wind output',M['wind'],'5EAAA8',False)])
ys=[2026,2029,2030,2035,2040,2050]
rows=[['R/MWh, real 2026/27']+[str(y) for y in ys]]
for lab,df,k in (('Flat load: Mod',M,'flat'),('Solar: Fast',Fa,'pv'),('Solar: Mod',M,'pv'),('Solar: Slow',Sl,'pv'),('Wind: Mod',M,'wind')):
    rows.append([lab]+[f(df.loc[y,k]) for y in ys])
table(s,320040,4846320,9235440,1060000,rows,[2.4]+[1]*6,sz=8,aligns=[L]+[R]*6)
bullets(s,5669280,1621013,3931920,3100000,'Reading the chart',[
 f'Today a solar plant offsets R{M.loc[2026,"pv"]:,.0f}/MWh of energy charge, close to the flat-load average, because midday is charged at the standard rate.',
 f'When midday becomes off-peak in 2030 this falls to R{M.loc[2030,"pv"]:,.0f}/MWh, and to R{M.loc[2035,"pv"]:,.0f}/MWh in 2035.',
 f'Solar still offsets far more under Megaflex than it earns in the model: the solar-weighted model price is R{M.loc[2035,"model_pv"]:,.0f}/MWh in 2035.',
 'Wind output is spread across the evening and night and offsets slightly more than the flat-load average throughout.'],sz=10.5)
source(s,'Real 2026/27 rand. Solar is a Northern Cape utility PV profile. Wind is the average of Western, Eastern and Northern Cape profiles. Energy charge only, before legacy charge and subsidies.',y=5990000)

# ---- move ----
lst=p.slides._sldIdLst; ids=list(lst); newids=ids[-len(new):]
for k,el in enumerate(newids): lst.remove(el); lst.insert(INS+k,el)
rws=list(p.slides[2].shapes[-1].table.rows)
rws[8].cells[1].text_frame.paragraphs[0].runs[0].text='Eskom Megaflex tariff: current charges, NERSA decisions and forecast'
rws[8].cells[2].text_frame.paragraphs[0].runs[0].text='Fast, Mod, Slow'
p.save(OUT); print('saved',len(p.slides))

# ================= build-up slide =================
import copy, pickle, numpy as np
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
SRC='/tmp/claude-0/-home-user/1d8ef42e-7a7c-535b-8f36-b8bab2b8e808/scratchpad/t16.pptx'
OUT='/mnt/project-files/3 Working/Report/261130 RSA Market Study v19 DRAFT.pptx'
G='2E5651'; TAG='ESKOM MEGAFLEX TARIFF'
p=Presentation(SRC); slides=list(p.slides); tmpl=slides[7]; lay=tmpl.slide_layout
INS=66; new=[]
DR=pickle.load(open('drv.pkl','rb')); R=PP_ALIGN.RIGHT; L=PP_ALIGN.LEFT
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



per=[('2028',[2028]),('2029',[2029]),('2030',[2030]),('2031-34',range(2031,2035)),('2035',[2035]),('2036-39',range(2036,2040)),('2040',[2040]),('2041-44',range(2041,2045)),('2045',[2045]),('2046-50',range(2046,2051))]
def tab(df,title):
    rows=[[title]+[n for n,_ in per]]
    def pc(v): return '-' if abs(v)<0.0005 else f'{v*100:+.1f}%'
    for lab,c in [('Fixed charge rebalancing','rebal'),('Time-of-use periods and rate structure','tou'),('Energy cost change (APV prices)','energy'),('Total change, real','total')]:
        rows.append([lab]+[pc(np.prod([1+df.loc[y,c] for y in ys])-1) for _,ys in per])
    rows.append(['Energy charge at end of period (R/MWh)']+[f'{df.loc[list(ys)[-1],"value"]:,.0f}' for _,ys in per])
    return rows
s=base('WEPS forecast: APV assumptions','From the NERSA baseline, the WEPS energy charge changes with three APV drivers: rebalancing, time-of-use reviews and energy cost')
t=table(s,320040,1508760,9235440,1940000,tab(DR['Mod']['pv'],'Mod: offset by solar (NERSA baseline R1,601)'),[3.3]+[1]*10,sz=8,aligns=[L]+[R]*10)
t2=table(s,320040,3610000,9235440,1940000,tab(DR['Mod']['flat'],'Mod: flat load (NERSA baseline R1,640)'),[3.3]+[1]*10,sz=8,aligns=[L]+[R]*10)
for tt in (t,t2):
    for ri in (4,5):
        for c in tt.rows[ri].cells:
            for para in c.text_frame.paragraphs:
                for r in para.runs: r.font.bold=True
source(s,'Real 2026/27 rand; add inflation of 4.5% a year for nominal values. Multi-year columns show the compounded change. Moving all solar hours to off-peak on today\'s tariff would cut the solar figure by 33%; the reviews deliver a cut of about 29% by 2040. The 2045 step is a rate review on unchanged periods.',y=5640000)
lst=p.slides._sldIdLst; ids=list(lst); newids=ids[-len(new):]
for k,el in enumerate(newids): lst.remove(el); lst.insert(INS+k,el)
p.save(OUT); print('saved',len(p.slides))
