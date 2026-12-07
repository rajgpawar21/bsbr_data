"""Independent re-computation of every statistic quoted in the paper (n = 20 firms), from raw files.
Run after verify_indicator_scores.py:  python3 code/verify_statistics.py"""
import os, pickle, pandas as pd, numpy as np
from scipy import stats
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
tot, ld, meta = pickle.load(open(os.path.join(ROOT,'results','verification','_scores.pkl'),'rb'))
fd = pd.read_excel(os.path.join(ROOT,'data','firm_data.xlsx'), sheet_name='Firm_Characteristics', header=2)
fd.columns = ['sno','ticker','name','hq','st','r21','r22','r23','r24','r25','biz','c21','c22','c23','c24','c25','mnc']
fd = fd[fd.ticker.notna() & fd.sno.notna()]
fd['ticker'] = fd.ticker.replace({'HATSUN':'HAP','MARICO':'Marico'})   # align ticker spellings between the two files
d = fd.set_index('ticker').copy()
d['lrev'] = np.log(d.r25.astype(float)); d['cap'] = d.c25.map({'Small':0,'Mid':1,'Large':2}); d['mnc'] = d.mnc.astype(float)
d['s21']=tot.FY21; d['s22']=tot.FY22; d['s25']=tot.FY25; d['l25']=ld.FY25; d['gain']=d.s25-d.s21
print('n firms joined:', d[['s22','s25']].dropna().shape[0])
def ci(r,n):
    z=np.arctanh(r); se=1/np.sqrt(n-3); return tuple(round(float(v),2) for v in np.tanh([z-1.96*se,z+1.96*se]))
def rep(xs,ys,lab,df=d):
    m=df[[xs,ys]].dropna(); n=len(m); r,p=stats.pearsonr(m[xs],m[ys]); rho,pr=stats.spearmanr(m[xs],m[ys])
    print(f'{lab:26s} n={n} r={r:.3f} p={p:.3f} CI95={ci(r,n)}  rho={rho:.3f} p={pr:.3f}')
print('--- Pearson / Spearman')
for t in ['s22','s25','l25','gain']:
    for xx in ['lrev','cap','mnc']: rep(xx,t,f'{xx}~{t}')
print('--- Kruskal-Wallis')
for t in ['s22','s25','l25']:
    for g in ['c25','mnc','biz']:
        gs={k:d.loc[d[g]==k,t].dropna() for k in d[g].unique()}
        H,p=stats.kruskal(*[v.values for v in gs.values() if len(v)>=2])
        print(f'{t} by {g:4s} H={H:.2f} p={p:.3f}', {str(k):(round(float(v.mean()),1),len(v)) for k,v in gs.items()})
print('--- Sensitivity: early adopters (ITC, Dabur, AWL) excluded, n=17')
ex=d.drop(['ITC','Dabur','AWL'])
for xx in ['lrev','cap']: rep(xx,'s22',f'excl {xx}~s22',ex)
print('FY22 mean', round(ex.s22.mean(),1), 'FY23 mean', round(tot.drop(['ITC','Dabur','AWL']).FY23.mean(),1))
print('--- Sensitivity: blank (N/A) cells excluded instead of scored 0')
print('FY21 mean', round(tot.drop(['AWL','Bikaji foods']).FY21.mean(),1), 'FY22 mean', round(tot.drop(['Bikaji foods']).FY22.mean(),1))
print('--- Group means by market-cap class, FY21..FY25')
for c in ['Large','Mid','Small']:
    idx=d.index[d.c25==c]; print(c,len(idx),tot.loc[idx].mean().round(1).tolist(),'sd',tot.loc[idx].std().round(1).tolist())
print('--- Power for n=20 (two-sided alpha .05, Fisher z)')
for r in [.3,.4,.5,.59]:
    z=np.arctanh(r)*np.sqrt(17); print(f'true r={r}: power={1-stats.norm.cdf(1.96-z)+stats.norm.cdf(-1.96-z):.2f}')
print('--- FY25 clusters')
print('total<=72:', int((tot.FY25<=72).sum()), '| tot>=95 & lead>=90:', list(tot.index[(tot.FY25>=95)&(ld.FY25>=90)]))
