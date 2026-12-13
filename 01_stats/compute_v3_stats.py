# -*- coding: utf-8 -*-
"""Reproducible v3 statistics: incremental discrimination, FDR, meta-analysis."""
import json, os
import numpy as np
import pandas as pd
from scipy import stats
from lifelines import CoxPHFitter

# Paths are resolved relative to this file so the archive runs anywhere.
#   <repo>/Code/01_stats/this_file  ->  <repo>/Code
HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.dirname(HERE)
OUT = os.path.join(CODE, 'outputs')
# Input tables produced by the upstream analysis pipeline (a1-a3 scripts).
# Set MT_DATA to the directory holding tcga_luad_scored.csv and
# table_immune_assoc.csv; see DATA_SOURCES.md.
AN = os.environ.get('MT_DATA', os.path.join(CODE, '_data'))
os.makedirs(OUT, exist_ok=True)

d = pd.read_csv(os.path.join(AN, 'tcga_luad_scored.csv'), index_col=0).reset_index(drop=True)
d['event'] = d['dead'].astype(int)
d['time'] = d['OS_time_days'].astype(float)
base = ['age10', 'male', 'stage_n']
full = base + ['MS4A1_z']
c0 = CoxPHFitter().fit(d[['time', 'event'] + base], 'time', 'event')
c1 = CoxPHFitter().fit(d[['time', 'event'] + full], 'time', 'event')
C0, C1 = c0.concordance_index_, c1.concordance_index_
lr = 2 * (c1.log_likelihood_ - c0.log_likelihood_)
rng = np.random.default_rng(20261213)
n = len(d); boot = []
for _ in range(400):
    s = d.iloc[rng.integers(0, n, n)].reset_index(drop=True)
    a = CoxPHFitter().fit(s[['time', 'event'] + base], 'time', 'event')
    b = CoxPHFitter().fit(s[['time', 'event'] + full], 'time', 'event')
    boot.append(b.concordance_index_ - a.concordance_index_)
boot = np.array(boot)


def bh(p):
    p = np.asarray(p, float); m = len(p); o = np.argsort(p); q = np.empty(m)
    q[o] = np.minimum.accumulate((p[o] * m / np.arange(1, m + 1))[::-1])[::-1]
    return np.minimum(q, 1)


t = pd.read_csv(os.path.join(AN, 'table_immune_assoc.csv'))
rec = []
for _, r in t.iterrows():
    for col in ['p', 'p_p', 'clr_p', 'clr_p_p']:
        rec.append(dict(cell=r.cell, test=col, p=float(r[col])))
f = pd.DataFrame(rec); f['q_BH_12tests'] = bh(f.p.values)
f.to_csv(os.path.join(OUT, 'Table3_qvalues.csv'), index=False)

cohorts = [('TCGA-LUAD', 0.7378801284115474, 0.6100163045379429, 0.8925451333912272),
           ('GSE31210', 0.6710393437843205, 0.4005940479647059, 1.124065130758419),
           ('GSE68465', 0.8323940032079618, 0.6956632968305604, 0.9959987536116024)]
y = np.array([np.log(c[1]) for c in cohorts])
se = np.array([(np.log(c[3]) - np.log(c[2])) / (2 * 1.96) for c in cohorts])
w = 1 / se ** 2
fix = (w * y).sum() / w.sum(); Q = (w * (y - fix) ** 2).sum()
C = w.sum() - (w ** 2).sum() / w.sum(); tau2 = max(0, (Q - 2) / C)
wr = 1 / (se ** 2 + tau2); re = (wr * y).sum() / wr.sum()
res = dict(n=len(d), events=int(d.event.sum()),
           C_baseline=float(C0), C_full=float(C1), delta_C=float(C1 - C0),
           delta_C_boot95CI=[float(x) for x in np.percentile(boot, [2.5, 97.5])],
           LR=float(lr), LR_p=float(stats.chi2.sf(lr, 1)),
           pooled_fixed=float(np.exp(fix)),
           pooled_fixed_CI=[float(np.exp(fix - 1.96 * np.sqrt(1 / w.sum()))),
                            float(np.exp(fix + 1.96 * np.sqrt(1 / w.sum())))],
           Q=float(Q), I2=float(max(0, (Q - 2) / Q * 100)), tau2=float(tau2),
           pooled_random=float(np.exp(re)),
           pooled_random_CI=[float(np.exp(re - 1.96 * np.sqrt(1 / wr.sum()))),
                            float(np.exp(re + 1.96 * np.sqrt(1 / wr.sum())))])
json.dump(res, open(os.path.join(OUT, 'v3_stats.json'), 'w'), indent=2)
print(json.dumps(res, indent=2))
print('\nTable 3 BH q values:\n', f.to_string(index=False))
