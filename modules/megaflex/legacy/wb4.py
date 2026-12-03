import pickle, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
d=pickle.load(open('fc.pkl','rb')); RES=d['RES']; CL=d['CLOCKS']
YEARS=list(range(2026,2051)); G='2E5651'
wb=Workbook(); ws=wb.active; ws.title='Assumptions'
hd=Font(bold=True,color='FFFFFF'); hf=PatternFill('solid',fgColor=G)
rows=[('Megaflex energy charge forecast','',''),('Basis','Megaflex, non-local authority, above 132 kV, transmission zone up to 300 km, excluding VAT',''),
('Price base','Real 2026/27 rand unless a sheet says nominal. Tariff year 2026 means 1 April 2026 to 31 March 2027 and is matched to model year 2026.',''),
('','',''),('Driver','Assumption','Value'),
('Starting tariff','Actual 2026/27 rates','see pathway sheets'),
('2027/28 increase','NERSA approved increase, nominal',0.0883),
('Inflation','Used to convert between real and nominal',0.045),
('Capacity charge step','Full generation capacity charge from 2028/29 (30% of the Eskom proposal before that). Energy rates cut in real terms, as in the South32 forecast',-0.056),
('Capacity charge 2026/27','R/kVA/month',10.65),
('Level after 2027/28','Flat in real terms, plus the rand rise in the trailing five-year average of the model hourly price since 2027 (pathway specific, average taken over years from 2027). Decreases are not passed through',''),
('Time-of-use reviews','New period definitions in 2030, 2035 and 2040, each based on Mod hourly prices for the three years before. Hours ranked by price within each season and day type, keeping today\'s number of peak, standard and off-peak hours. Definitions held after 2040.',''),
('Rate structure at reviews','Each of the six rates moves by the rand change in the model price for its period since 2027, then all six are scaled to the level. Reviews of rates in 2030, 2035, 2040 and 2045. Between reviews all six rates move by the same percentage.',''),
('Other energy charges','Legacy charge, subsidies and ancillary charge follow the 2027/28 increase and are then flat in real terms',''),
('Solar and wind weighting','Hourly Megaflex energy rate weighted by a Northern Cape utility PV profile and by the average of Western Cape, Eastern Cape and Northern Cape wind profiles',''),
('Public holidays','Not modelled',''),]
for r in rows: ws.append(r)
ws['A1'].font=Font(bold=True,size=14)
for c in ws[5]: c.font=hd; c.fill=hf
ws.column_dimensions['A'].width=28; ws.column_dimensions['B'].width=110; ws.column_dimensions['C'].width=18
for r in ws.iter_rows(min_row=2):
    for c in r: c.alignment=Alignment(wrap_text=True,vertical='top')
# clock
wc=wb.create_sheet('TOU periods'); wc.append(['Review','Season','Day']+[f'{h:02d}' for h in range(24)])
col={'P':'F05945','S':'F2C94C','O':'5EAAA8'}
for R,c in CL.items():
    if R==2045: continue
    for s in 'HL':
        for dname,dk in (('Weekday','wd'),('Saturday','sat'),('Sunday','sun')):
            wc.append(['Today' if R==0 else f'From {R}','High demand (Jun-Aug)' if s=='H' else 'Low demand (Sep-May)',dname]+list(c[(s,dk)]))
            for i in range(24):
                cell=wc.cell(wc.max_row,4+i); cell.fill=PatternFill('solid',fgColor=col[cell.value]); cell.alignment=Alignment(horizontal='center')
for c in wc[1]: c.font=hd; c.fill=hf
wc.column_dimensions['A'].width=12; wc.column_dimensions['B'].width=24; wc.column_dimensions['C'].width=10
for i in range(24): wc.column_dimensions[L(4+i)].width=4
wc.append([]); wc.append(['P = peak, S = standard, O = off-peak. Hour shown is the hour starting.'])
real28=1.0883/1.045
oth={'Legacy charge (R/MWh)':208.9,'Electrification and rural subsidy (R/MWh)':53.7,'Affordability subsidy (R/MWh)':51.0,'Ancillary service charge (R/MWh)':3.7}
for sc in ['Fast','Mod','Slow']:
    df=RES[sc]; w=wb.create_sheet(sc)
    w.append([f'{sc} pathway: Megaflex forecast, real 2026/27 rand']); w['A1'].font=Font(bold=True,size=13)
    w.append(['Tariff year starting 1 April']+YEARS)
    for c in w[2]: c.font=hd; c.fill=hf
    w.append(['Inflation index']+[round(1.045**(y-2026),4) for y in YEARS])
    def add(label,vals,bold=False):
        w.append([label]+[round(float(v),1) for v in vals])
        if bold: w.cell(w.max_row,1).font=Font(bold=True)
    w.append(['Energy rates (R/MWh)']); w.cell(w.max_row,1).font=Font(bold=True)
    for k,lab in [('HP','High season peak'),('HS','High season standard'),('HO','High season off-peak'),('LP','Low season peak'),('LS','Low season standard'),('LO','Low season off-peak')]: add(lab,df[k])
    r_first=5; r_last=w.max_row
    add('Average for a flat load',df['flat'],True); add('Average weighted by solar output',df['pv']); add('Average weighted by wind output',df['wind'])
    w.append([]); w.append(['Other charges']); w.cell(w.max_row,1).font=Font(bold=True)
    for lab,v in oth.items(): add(lab,[v if y==2026 else v*real28 for y in YEARS])
    add('Generation capacity charge (R/kVA/month)',[10.65 if y==2026 else 10.65*real28 if y==2027 else 10.65*real28/0.3 for y in YEARS])
    w.append([]); w.append(['Drivers']); w.cell(w.max_row,1).font=Font(bold=True)
    add('Model average hourly price (R/MWh)',df['model']); add('Regulated level before energy cost change (R/MWh)',df['ereg']); add('Energy cost change passed through (R/MWh)',df['level']-df['ereg'])
    add('Model price weighted by solar output (R/MWh)',df['model_pv'])
    w.append([]); w.append(['Nominal rand (inflation 4.5% a year)']); w.cell(w.max_row,1).font=Font(bold=True)
    nr=w.max_row
    for r in list(range(r_first,r_last+4)):
        lab=w.cell(r,1).value
        w.append([lab]+[f'=ROUND({L(2+i)}{r}*{L(2+i)}$3,1)' for i in range(len(YEARS))])
    w.column_dimensions['A'].width=48
    for i in range(len(YEARS)): w.column_dimensions[L(2+i)].width=9
    w.freeze_panes='B3'
    for row in w.iter_rows(min_row=3,min_col=2):
        for c in row: c.number_format='#,##0' if (c.row!=3) else '0.000'
    for r in range(1,w.max_row+1):
        if w.cell(r,1).value and 'capacity charge' in str(w.cell(r,1).value):
            for c in w[r][1:]: c.number_format='0.00'
DR=pickle.load(open('drv.pkl','rb'))
wd=wb.create_sheet('Drivers',1)
wd.append(['Driver build-up: yearly change in the Megaflex energy charge by driver, real terms']); wd['A1'].font=Font(bold=True,size=13)
for sc in ['Fast','Mod','Slow']:
    for col,nm in (('flat','flat load'),('pv','weighted by solar output'),('wind','weighted by wind output')):
        df=DR[sc][col]; wd.append([]); wd.append([f'{sc}: {nm}']+list(df.index))
        for c in wd[wd.max_row]: c.font=hd; c.fill=hf
        for lab,k in [('NERSA increase above inflation','nersa'),('Fixed charge rebalancing','rebal'),('Time-of-use periods and rate structure','tou'),('Energy cost change (model prices)','energy'),('Total change, real','total')]:
            wd.append([lab]+[round(float(v),4) for v in df[k]])
            for c in wd[wd.max_row][1:]: c.number_format='0.0%'
        wd.append(['Inflation']+[0.045]*len(df))
        for c in wd[wd.max_row][1:]: c.number_format='0.0%'
        wd.append(['Energy charge (R/MWh, real 2026/27)']+[round(float(v),1) for v in df['value']])
        for c in wd[wd.max_row][1:]: c.number_format='#,##0'
wd.column_dimensions['A'].width=48
import os
os.makedirs('/mnt/project-files/3 Working/Megaflex',exist_ok=True)
out='/mnt/project-files/3 Working/Megaflex/261130 Megaflex forecast v4 DRAFT.xlsx'; wb.save(out); print(out)
