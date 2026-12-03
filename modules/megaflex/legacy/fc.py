import pandas as pd, numpy as np, pickle
D=pickle.load(open('prices.pkl','rb')); prof=pd.read_pickle('profiles.pkl').iloc[:8760]
pv=pd.to_numeric(prof['NC_PV_Utility']).values.astype(float)
wind=np.mean([pd.to_numeric(prof[c]).values.astype(float) for c in ['WC_Wind','EC_Wind','NC_Wind']],axis=0)
YEARS=list(range(2026,2051)); INFL=0.045; REVIEWS=[2030,2035,2040,2045]
E26={'HP':6232.3,'HS':1558.1,'HO':1038.7,'LP':2586.5,'LS':1454.3,'LO':1038.7}
HRS={'HP':330,'HS':843,'HO':1035,'LP':975,'LS':2496,'LO':3081}
K=list(E26)
real28=1.0883/(1+INFL); GCCCUT=0.056
C0={('H','wd'):'OOOOOOPPSSSSSSSSSPPPSSOO',('L','wd'):'OOOOOOSPPSSSSSSSSSPPPSOO',('H','sat'):'OOOOOOOSSSSSOOOOOOSSOOOO',('L','sat'):'OOOOOOOSSSSSOOOOOOSSOOOO',('H','sun'):'OOOOOOOOOOOOOOOOOOSSOOOO',('L','sun'):'OOOOOOOOOOOOOOOOOOSSOOOO'}
CNT={'wd':(5,11),'sat':(0,7),'sun':(0,2)}
def cal(y):
    idx=pd.date_range(f'{y}-01-01',periods=8760,freq='h')
    sea=np.where(idx.month.isin([6,7,8]),'H','L'); dt=np.where(idx.dayofweek<5,'wd',np.where(idx.dayofweek==5,'sat','sun'))
    return idx,sea,dt
def labels(clock,y):
    idx,sea,dt=cal(y)
    return np.array([s+clock[(s,d)][h] for s,d,h in zip(sea,dt,idx.hour)])
def hourly(p,years):
    out={}
    for s in 'HL':
        for d in ('wd','sat','sun'):
            acc=np.zeros(24)
            for y in years:
                idx,sea,dt=cal(y); m=(sea==s)&(dt==d); v=p[y].values
                acc+=pd.Series(v[m]).groupby(idx.hour[m]).mean().values
            out[(s,d)]=acc/len(years)
    return out
def derive_clock(p,years):
    hp=hourly(p,years); c={}
    for (s,d),v in hp.items():
        npk,nst=CNT[d]; o=np.argsort(-v); lab=['O']*24
        for r,h in enumerate(o): lab[h]='P' if r<npk else ('S' if r<npk+nst else 'O')
        c[(s,d)]=''.join(lab)
    return c
def period_avg(p,years,clock):
    r={k:[] for k in K}
    for y in years:
        lab=labels(clock,y); v=p[y].values
        for k in K: r[k].append(v[lab==k].mean())
    return {k:np.mean(v) for k,v in r.items()}
def wavg(rates): return sum(rates[k]*HRS[k] for k in K)/8760
RES={}; CLOCKS={0:C0}
for R in REVIEWS: CLOCKS[R]=derive_clock(D['Mod'],[R-3,R-2,R-1])
CLOCKS[2030][('H','wd')]='OOOOSSSSSSSSOOOOSPPPPPSS'
CLOCKS[2045]=CLOCKS[2040]
for sc in ['Fast','Mod','Slow']:
    p=D[sc]; mavg={y:p[y].mean() for y in YEARS}
    ereg={y:(wavg(E26) if y==2026 else wavg(E26)*real28 if y==2027 else wavg(E26)*real28*(1-GCCCUT)) for y in YEARS}
    delta={}; run=0.0
    for y in YEARS:
        if y>=2028: run=max(run,np.mean([mavg[k] for k in range(max(2027,y-4),y+1)])-mavg[2027])   # five-year average, decreases not passed through
        delta[y]=run
    level={y:ereg[y]+delta[y] for y in YEARS}
    base={k:E26[k]*real28*(1-GCCCUT) for k in K}
    mref=period_avg(p,[2027],C0)
    rows=[]; clock=C0; struct=dict(E26)
    for y in YEARS:
        if y in REVIEWS:
            clock=CLOCKS[y]; m=period_avg(p,[y-3,y-2,y-1],clock)
            struct={k:base[k]+m[k]-mref[k] for k in K}
        rates={k:struct[k]*level[y]/wavg(struct) for k in K}
        lab=labels(clock,y); h=np.array([rates[l] for l in lab])
        row={'year':y,'model':mavg[y],'level':level[y],'ereg':ereg[y],**rates,'flat':h.mean(),'pv':(h*pv).sum()/pv.sum(),'wind':(h*wind).sum()/wind.sum(),
             'model_pv':(p[y].values*pv).sum()/pv.sum()}
        rows.append(row)
    RES[sc]=pd.DataFrame(rows).set_index('year')
pickle.dump({'RES':RES,'CLOCKS':CLOCKS},open('fc.pkl','wb'))
pd.set_option('display.width',250)
for R,c in CLOCKS.items():
    print(R); [print('  ',k,v) for k,v in c.items()]
for sc in RES: print(sc); print(RES[sc].loc[[2026,2027,2028,2029,2030,2034,2035,2039,2040,2045,2050]].round(0).to_string())
