"""Independent check of the scoring: rebuilds firm-year scores straight from the raw indicator workbook
(without the beautify/score scripts) and prints the headline numbers used in the paper.
Run from repo root:  python3 code/verify_indicator_scores.py
Scoring: Disclosure=Yes -> 1 (0.5 if Information=Partial); No -> 0; blank -> excluded (counts 0 in totals)."""
import os, pandas as pd, numpy as np, pickle
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'results', 'verification'); os.makedirs(OUT, exist_ok=True)
x = pd.read_excel(os.path.join(ROOT, 'data', 'Indicator_data_of_food_companies.xlsx'), sheet_name=None, header=None)
FY = [(5,6),(8,9),(11,12),(14,15),(17,18)]
names = [k for k in x if k != 'COUNT ']
meta = None; S = {}
for n in names:
    df = x[n].iloc[3:].reset_index(drop=True); df = df[pd.to_numeric(df[0], errors='coerce').notna()].reset_index(drop=True)
    if meta is None: meta = df[[0,1,2,3]].copy(); meta.columns = ['sl','type','sec','sub']
    arr = np.full((len(df),5), np.nan)
    for j,(d,i) in enumerate(FY):
        for r in range(len(df)):
            dv = df.iloc[r,d]; iv = df.iloc[r,i]
            if pd.isna(dv): continue
            dv = str(dv).strip()
            arr[r,j] = 0 if dv=='No' else (0.5 if str(iv).strip()=='Partial' else 1.0) if dv=='Yes' else np.nan
    S[n] = arr
print('indicators', len(meta), meta['type'].value_counts().to_dict(), 'sections', meta['sec'].value_counts(dropna=False).to_dict())
for n in names:
    nn = np.isnan(S[n]).sum(0)
    if nn.sum(): print('blank cells', n, nn.tolist())
yrs = ['FY21','FY22','FY23','FY24','FY25']
tot = pd.DataFrame({n: np.nansum(S[n],0) for n in names}).T/140*100; tot.columns = yrs
lead = meta['type'].values == 'Leadership'
ld = pd.DataFrame({n: np.nansum(S[n][lead],0) for n in names}).T/39*100; ld.columns = yrs
print(tot.round(1).to_string())
print('mean', tot.mean().round(2).tolist(), 'sd', tot.std().round(2).tolist())
print('min', tot.min().round(1).tolist(), 'max', tot.max().round(1).tolist())
print('gain FY21-FY25', round(tot.FY25.mean()-tot.FY21.mean(),2), 'share in FY22->23', round((tot.FY23.mean()-tot.FY22.mean())/(tot.FY25.mean()-tot.FY21.mean()),3))
A = np.where(np.isnan(np.stack([S[n] for n in names])), 0, np.stack([S[n] for n in names]))
print('--- mean indicator score (0-1) by type and year')
for t in ['General','Process','Essential','Leadership']:
    print(t, A[:, meta['type'].values==t, :].mean(axis=(0,1)).round(3).tolist())
print('--- by subsection (mean 0-1) FY21..FY25')
for s in meta['sub'].unique():
    m = meta['sub'].values == s
    print(f'{s[:45]:45s} n={m.sum():3d}', [round(A[:,m,y].mean(),2) for y in range(5)])
tot.to_csv(os.path.join(OUT,'total_scores_pct.csv')); ld.to_csv(os.path.join(OUT,'leadership_scores_pct.csv'))
pickle.dump((tot, ld, meta), open(os.path.join(OUT,'_scores.pkl'),'wb'))
