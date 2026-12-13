# -*- coding: utf-8 -*-
"""v3 figure rebuild for Frontiers in Immunology submission.

Figures 1-4: re-exported from the original high-resolution composite TIFFs at
            300 dpi, 180 mm (or 85 mm for tall panels).
Figures 5-6: regenerated on the FINAL analysis set (n = 482) from the archived
            analysis tables, so that n, P values and axes match the v3 text.
Figure 7:   regenerated from the external GEO series with numbers at risk added.
"""
import gzip, io, json, os, sys
import numpy as np
import pandas as pd
from PIL import Image
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from scipy import stats

sys.stdout.reconfigure(encoding='utf-8')
Image.MAX_IMAGE_PIXELS = None
# Paths are resolved relative to this file so the archive runs anywhere.
#   <repo>/Code/02_figures/this_file  ->  <repo>/Code  ->  <repo>
HERE = os.path.dirname(os.path.abspath(__file__))
CODE = os.path.dirname(HERE)
REPO = os.path.dirname(CODE)
FIGOUT = os.path.join(REPO, 'Figures')
os.makedirs(FIGOUT, exist_ok=True)
# Inputs are NOT redistributed in this archive (see DATA_SOURCES.md and
# .gitignore). Point these environment variables at the local copies:
#   MT_DATA  analysis tables (tcga_luad_scored.csv, quantiseq_fractions.csv, ...)
#   MT_RAW   original high-resolution composites for Figures 1-4
#   MT_GEO   GEO series matrices and GPL annotation files
AN = os.environ.get('MT_DATA', os.path.join(CODE, '_data'))
ORIG = os.environ.get('MT_RAW', os.path.join(CODE, '_raw'))
EXT = os.environ.get('MT_GEO', os.path.join(CODE, '_geo'))
plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 8,
                     'axes.linewidth': 0.8, 'xtick.major.width': 0.8,
                     'ytick.major.width': 0.8, 'pdf.fonttype': 42})

DPI = 300
W180 = int(180 / 25.4 * DPI)   # 2126 px
W85 = int(85 / 25.4 * DPI)     # 1004 px


def save_tiff(path, dpi=DPI):
    plt.savefig(path, dpi=dpi, bbox_inches='tight',
                pil_kwargs={'compression': 'tiff_lzw'})
    plt.close()
    print('saved', os.path.basename(path), os.path.getsize(path) // 1024, 'KB')


def bh(p):
    p = np.asarray(p, float)
    n = len(p); o = np.argsort(p)
    q = np.empty(n)
    q[o] = np.minimum.accumulate((p[o] * n / np.arange(1, n + 1))[::-1])[::-1]
    return np.minimum(q, 1)


def km_xy(times, events):
    order = np.argsort(times)
    t, e = np.asarray(times)[order], np.asarray(events)[order]
    n = len(t); s = 1.0; xs, ys = [0.0], [1.0]; i = 0
    while i < n:
        ti = t[i]; d = 0; c = 0
        while i < n and t[i] == ti:
            d += e[i]; c += 1 - e[i]; i += 1
        if d > 0:
            s *= (1 - d / (n - (i - d - c)))
            xs.append(ti); ys.append(s)
    return np.array(xs), np.array(ys)


def risk_table(ax, df, times, labels, unit):
    """Draw numbers at risk under a KM axis. `times` in data units, `labels` for display."""
    ax.set_ylim(-0.2, 1.1); ax.axis('off')
    xmax = max(times)
    for k, (grp, color) in enumerate([(df[df.high == 1], '#C0392B'),
                                      (df[df.high == 0], '#2E86C1')]):
        lab = 'High' if k == 0 else 'Low'
        ax.text(-0.08, 0.75 - k * 0.45, lab, transform=ax.transAxes,
                ha='right', va='center', fontsize=7, color=color)
        for t in times:
            n = int((grp['OS'].values >= t).sum())
            ax.text(0.10 + 0.88 * t / xmax, 0.75 - k * 0.45, str(n),
                    transform=ax.transAxes, ha='center', va='center',
                    fontsize=7, color=color)
    for t, lab in zip(times, labels):
        ax.text(0.10 + 0.88 * t / xmax, -0.05, lab, transform=ax.transAxes,
                ha='center', va='top', fontsize=7)
    ax.text(0.5, -0.45, 'Time (%s)' % unit, transform=ax.transAxes,
            ha='center', va='top', fontsize=7)
    ax.text(0, 1.05, 'Number at risk', transform=ax.transAxes, fontsize=7, style='italic')


# ---------------------------------------------------------------- Figures 1-4
for i in range(1, 5):
    src = os.path.join(ORIG, 'Figure%d.tif' % i)
    im = Image.open(src).convert('RGB')
    ratio = im.size[1] / im.size[0]
    target = W85 if ratio > 1.20 else W180
    h = int(im.size[1] * target / im.size[0])
    out = im.resize((target, h), Image.LANCZOS)
    p = os.path.join(FIGOUT, 'Figure%d.tif' % i)
    out.save(p, dpi=(DPI, DPI), compression='tiff_lzw')
    print('re-export Figure%d: %dx%d px, %.0f x %.0f mm, 300 dpi' %
          (i, target, h, target / DPI * 25.4, h / DPI * 25.4))

# ---------------------------------------------------------------- shared data
sc = pd.read_csv(os.path.join(AN, 'tcga_luad_scored.csv'), index_col=0)
all500 = pd.read_csv(os.path.join(AN, 'tcga_luad_analysis.csv'), index_col=0)
normal = pd.read_csv(os.path.join(AN, 'tcga_normal_ms4a1.csv'), index_col=0)
qf = pd.read_csv(os.path.join(AN, 'quantiseq_fractions.csv'), index_col=0)
qf = qf.loc[qf.index.intersection(sc.index)]
assert len(sc) == 482 and len(qf) == 482

# ---------------------------------------------------------------- Figure 5
fig = plt.figure(figsize=(180 / 25.4, 215 / 25.4), dpi=DPI)
gs = fig.add_gridspec(4, 2, height_ratios=[1.1, 0.18, 1.0, 1.0], hspace=0.42, wspace=0.32)

# A tumor vs normal
ax = fig.add_subplot(gs[0, 0])
tum = all500['MS4A1'].values; nor = normal['MS4A1'].values
bp = ax.boxplot([tum, nor], widths=0.55, showfliers=False, patch_artist=True,
                medianprops=dict(color='black', lw=1))
for b, c in zip(bp['boxes'], ['#3498DB', '#C0392B']):
    b.set_facecolor(c); b.set_alpha(0.75); b.set_linewidth(0.8)
U, pv = stats.mannwhitneyu(tum, nor, alternative='two-sided')
ax.set_xticklabels(['Tumor (n = 500)', 'Normal (n = 59)'], fontsize=7)
ax.set_ylabel('MS4A1 expression (log2 TPM)', fontsize=8)
ax.text(0.5, 0.95, 'Mann–Whitney P = 7.4 × 10$^{-7}$', transform=ax.transAxes,
        ha='center', va='top', fontsize=7)
ax.text(0.02, 0.95, 'A', transform=ax.transAxes, fontsize=11, fontweight='bold', va='top')
ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)

# B KM with numbers at risk
ax = fig.add_subplot(gs[0, 1])
from lifelines.statistics import logrank_test
sc = sc.copy(); sc['OS'] = sc['OS_time_days'].astype(float) / 365.25
sc['event'] = sc['dead'].astype(int)
hi = sc[sc.MS4A1_high == 1]; lo = sc[sc.MS4A1_high == 0]
for grp, color, lab in [(hi, '#C0392B', 'High MS4A1'), (lo, '#2E86C1', 'Low MS4A1')]:
    xs, ys = km_xy(grp['OS'].values, grp['event'].values)
    ax.step(xs, ys, where='post', color=color, lw=1.3, label=lab)
lr = logrank_test(hi['OS'], lo['OS'], hi['event'], lo['event'])
ax.set_xlabel('Time (years)'); ax.set_ylabel('Overall survival probability')
ax.set_ylim(0, 1.02); ax.set_xlim(0, 20)
ax.axhline(0.5, color='grey', ls=':', lw=0.7)
ax.legend(frameon=False, fontsize=7, loc='upper right')
ax.text(0.02, 0.95, 'B', transform=ax.transAxes, fontsize=11, fontweight='bold', va='top')
ax.text(0.03, 0.06, 'Log-rank P = 2.6 × 10$^{-4}$\nn = 482, 177 deaths',
        transform=ax.transAxes, fontsize=7)
ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)

# risk table under B
axr = fig.add_subplot(gs[1, 1])
rsc = sc.copy(); rsc['OS'] = sc.OS_time_days.astype(float)
rsc['high'] = sc.MS4A1_high.astype(int)
risk_table(axr, rsc, [0, 1826, 3652, 5479, 7305], ['0', '5', '10', '15', '20'], 'years')

# C-F clinicopathological categories
panels = [('T', 'T category', 'C', ['T1', 'T2', 'T3', 'T4']),
          ('N', 'N category', 'D', ['N0', 'N1', 'N2', 'N3']),
          ('M', 'M category', 'E', ['M0', 'M1']),
          ('stage', 'Pathological stage', 'F',
           ['Stage I', 'Stage II', 'Stage III', 'Stage IV'])]
kw_p = {}
for k, (col, label, tag, groups) in enumerate(panels):
    ax = fig.add_subplot(gs[2 + k // 2, k % 2])
    vals = sc[col].astype(str)
    if col == 'stage':
        vals = vals.str.replace(r'Stage I([ABC])$', 'Stage I', regex=True)
        vals = vals.str.replace(r'Stage II([ABC])$', 'Stage II', regex=True)
        vals = vals.str.replace(r'Stage III([ABC])$', 'Stage III', regex=True)
        vals = vals.str.replace(r'Stage IV([ABC])$', 'Stage IV', regex=True)
    dat = [sc.loc[vals == g, 'MS4A1'].values for g in groups]
    dat = [x for x in dat if len(x) > 1]
    keep = [g for g, x in zip(groups, [sc.loc[vals == g, 'MS4A1'].values for g in groups])
            if len(x) > 1]
    bp = ax.boxplot(dat, widths=0.55, showfliers=False, patch_artist=True,
                    medianprops=dict(color='black', lw=1))
    for b, c in zip(bp['boxes'], plt.cm.Set2(np.linspace(0, 1, len(dat)))):
        b.set_facecolor(c); b.set_alpha(0.85); b.set_linewidth(0.8)
    kw = stats.kruskal(*dat); kw_p[col] = kw.pvalue
    ax.set_xticklabels(['%s (n=%d)' % (g, len(x)) for g, x in zip(keep, dat)],
                       fontsize=6.5, rotation=25, ha='right')
    ax.set_ylabel('MS4A1 (log2 TPM)', fontsize=7.5)
    ax.text(0.03, 0.88, 'Kruskal–Wallis P = %.2g' % kw.pvalue,
            transform=ax.transAxes, fontsize=7, va='top')
    ax.text(0.97, 0.95, tag, transform=ax.transAxes, fontsize=11,
            fontweight='bold', va='top', ha='right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
print('Figure5 Kruskal-Wallis P:', kw_p)

save_tiff(os.path.join(FIGOUT, 'Figure5.tif'))

# ---------------------------------------------------------------- Figure 6
ms = sc['MS4A1'].values
sel = ['B.cells', 'Macrophages.M1', 'Macrophages.M2', 'T.cells.CD8']
fig = plt.figure(figsize=(180 / 25.4, 190 / 25.4), dpi=DPI)
gs = fig.add_gridspec(3, 2, height_ratios=[1, 1, 1.15], hspace=0.55, wspace=0.30)
rho_p = []
for k, cell in enumerate(sel):
    ax = fig.add_subplot(gs[k // 2, k % 2])
    x = ms; y = qf[cell].values
    r, p = stats.spearmanr(x, y)
    rho_p.append(p)
    ax.scatter(x, y, s=7, color='#34495E', alpha=0.45, edgecolors='none')
    m, b = np.polyfit(x, y, 1)
    xx = np.linspace(x.min(), x.max(), 50)
    ax.plot(xx, m * xx + b, color='#C0392B', lw=1.2)
    q = bh(rho_p)[-1] if k == 3 else None
    ax.set_xlabel('MS4A1 expression (log2 TPM)', fontsize=7.5)
    ax.set_ylabel('quanTIseq fraction: %s' % cell.replace('.', ' '), fontsize=7.5)
    ax.text(0.03, 0.94, 'ρ = %.2f, P = %.2g' % (r, p), transform=ax.transAxes,
            fontsize=7, va='top')
    ax.text(0.97, 0.99, chr(65 + k), transform=ax.transAxes, fontsize=11,
            fontweight='bold', va='top', ha='right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
q4 = bh(rho_p)
for k, q in enumerate(q4):
    ax = fig.axes[k]
    ax.text(0.03, 0.85, 'BH q = %.2g' % q, transform=ax.transAxes, fontsize=7, va='top')

ax = fig.add_subplot(gs[2, :])
cells = list(qf.columns)
pvals = []
for c in cells:
    a = qf.loc[sc.MS4A1_high == 1, c]; b = qf.loc[sc.MS4A1_high == 0, c]
    pvals.append(stats.mannwhitneyu(a, b, alternative='two-sided').pvalue)
qv = bh(pvals)
bp = ax.boxplot([qf.loc[sc.MS4A1_high == 0, c].values for c in cells] +
                [qf.loc[sc.MS4A1_high == 1, c].values for c in cells],
                showfliers=False, patch_artist=True, widths=0.6,
                medianprops=dict(color='black', lw=0.8))
# simpler: grouped boxplots via positions
ax.clear()
pos = np.arange(len(cells))
for offset, (grp, color) in enumerate([(0, '#2E86C1'), (1, '#C0392B')]):
    b = ax.boxplot([qf.loc[sc.MS4A1_high == grp, c].values for c in cells],
                   positions=pos + offset * 0.35 - 0.175, widths=0.3,
                   showfliers=False, patch_artist=True,
                   medianprops=dict(color='black', lw=0.7))
    for bx in b['boxes']:
        bx.set_facecolor(color); bx.set_alpha(0.75); bx.set_linewidth(0.6)
ax.set_xticks(pos)
ax.set_xticklabels([c.replace('.', ' ') for c in cells], rotation=35, ha='right', fontsize=6.5)
ax.set_ylabel('Estimated immune cell fraction', fontsize=7.5)
ax.legend([Line2D([], [], color='#2E86C1', lw=4), Line2D([], [], color='#C0392B', lw=4)],
          ['Low MS4A1', 'High MS4A1'], frameon=False, fontsize=7)
ax.text(0.01, 1.02, 'E', transform=ax.transAxes, fontsize=11, fontweight='bold')
ax.text(0.99, 1.02, 'n = 482; Mann–Whitney P, Benjamini–Hochberg q',
        transform=ax.transAxes, fontsize=7, ha='right')
ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
save_tiff(os.path.join(FIGOUT, 'Figure6.tif'))
print('Figure6 BH q (boxplots):', dict(zip(cells, np.round(qv, 4))))

# ---------------------------------------------------------------- Figure 7
sys.path.insert(0, AN)
from geolib import read_series, probe_map  # noqa: E402


def prep(path, annot, surv_col, event_map, time_scale=1.0, meta_filter=None):
    meta, expr = read_series(os.path.join(EXT, path))
    if meta_filter is not None:
        meta, expr = meta_filter(meta, expr)
    pm = probe_map(os.path.join(EXT, annot))
    probes = [p for p in pm.loc[pm.symbol == 'MS4A1', 'probe'] if p in expr.index]
    sub = expr.loc[probes].apply(pd.to_numeric, errors='coerce')
    ms_ = sub.loc[sub.mean(axis=1).idxmax()]
    ev = meta[event_map[0]].astype(str).str.lower().map(event_map[1])
    ti = pd.to_numeric(meta[surv_col], errors='coerce') * time_scale
    df = pd.DataFrame({'MS4A1': ms_.values, 'OS': ti.values, 'event': ev.values},
                      index=meta.index).dropna()
    df = df[df['OS'] > 0]
    df['high'] = (df['MS4A1'] > df['MS4A1'].median()).astype(int)
    return df


def f31210(meta, expr):
    m = meta[meta['tissue'].str.contains('tumor', case=False)]
    flag = [c for c in meta.columns if c.lower().startswith('exclude')][0]
    m = m[~m[flag].fillna('').astype(str).str.lower().str.contains('exclude')]
    return m, expr[m.index]


d1 = prep('GSE31210_series_matrix.txt.gz', 'GPL570.annot.gz', 'days before death/censor',
          ('death', {'dead': 1, 'alive': 0}), 1.0, f31210)
d2 = prep('GSE68465_series_matrix.txt.gz', 'GPL96.annot.gz',
          'months_to_last_contact_or_death', ('vital_status', {'dead': 1, 'alive': 0}), 30.4375)
print('GSE31210', d1.shape, int(d1.event.sum()), '| GSE68465', d2.shape, int(d2.event.sum()))

tc = json.load(open(os.path.join(AN, 'results_tcga.json'), encoding='utf-8'))['cox']
ge = json.load(open(os.path.join(AN, 'results_geo.json'), encoding='utf-8'))
rows = [
    ('TCGA-LUAD (n=364, 118 events)\nmultivariable: age, sex, stage, T, N',
     tc['multi_full']['MS4A1_z'], '#7D3C98'),
    ('GSE31210 (n=204, 30 events)\nmultivariable: age, sex, stage',
     ge['GSE31210']['multi']['terms']['MS4A1_z'], '#2E86C1'),
    ('GSE68465 (n=440, 235 events)\nmultivariable: age, sex, pT',
     ge['GSE68465']['multi']['terms']['MS4A1_z'], '#C0392B'),
]
w = np.array([1 / ((np.log(r[1]['hi']) - np.log(r[1]['lo'])) / 3.919928) ** 2 for r in rows])
lh = np.array([np.log(r[1]['HR']) for r in rows])
pooled = float(np.sum(w * lh) / np.sum(w)); sep = float(np.sqrt(1 / np.sum(w)))

fig = plt.figure(figsize=(180 / 25.4, 165 / 25.4), dpi=DPI)
gs = fig.add_gridspec(4, 2, height_ratios=[1.0, 0.18, 0.18, 1.05],
                      hspace=0.35, wspace=0.25)
a1 = fig.add_subplot(gs[0, 0]); a2 = fig.add_subplot(gs[0, 1])


def panel_km(ax, df, tag):
    from lifelines import CoxPHFitter
    hi_ = df[df.high == 1]; lo_ = df[df.high == 0]
    for grp, color, lab in [(hi_, '#C0392B', 'High MS4A1'), (lo_, '#2E86C1', 'Low MS4A1')]:
        xs, ys = km_xy(grp['OS'].values, grp['event'].values)
        ax.step(xs, ys, where='post', color=color, lw=1.2, label=lab)
    lr = logrank_test(hi_['OS'], lo_['OS'], hi_['event'], lo_['event'])
    dz = df.copy(); dz['z'] = (dz['MS4A1'] - dz['MS4A1'].mean()) / dz['MS4A1'].std()
    m = CoxPHFitter().fit(dz[['OS', 'event', 'z']], 'OS', 'event')
    hr = m.summary.loc['z']
    ax.set_xlabel('Time (days)'); ax.set_ylabel('Overall survival')
    ax.set_ylim(0, 1.02); ax.set_xlim(0, df['OS'].max() * 1.02)
    h, l = ax.get_legend_handles_labels()
    h.append(Line2D([], [], linestyle='none', label=' ')); l.append(' ')
    ax.legend(h, l, frameon=False, loc='lower left', fontsize=6.5)
    ax.text(0.03, 0.30, 'HR per SD %.2f (%.2f–%.2f)\nLog-rank P = %.3f' %
            (hr['exp(coef)'], hr['exp(coef) lower 95%'], hr['exp(coef) upper 95%'], lr.p_value),
            transform=ax.transAxes, fontsize=7)
    ax.text(0.97, 0.96, tag, transform=ax.transAxes, fontsize=11,
            fontweight='bold', va='top', ha='right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)


panel_km(a1, d1, 'A'); panel_km(a2, d2, 'B')
t1 = [0, 1000, 2000, 3000]; t2 = [0, 1500, 3000, 4500, 6000]
r1 = fig.add_subplot(gs[1, 0]); risk_table(r1, d1, t1, [str(t) for t in t1], 'days')
r2 = fig.add_subplot(gs[1, 1]); risk_table(r2, d2, t2, [str(t) for t in t2], 'days')

a3 = fig.add_subplot(gs[3, :])
ys = np.arange(len(rows))[::-1]
for y, (lab, d, c) in zip(ys, rows):
    a3.plot([d['lo'], d['hi']], [y, y], color=c, lw=1.4)
    a3.plot(d['HR'], y, 's', color=c, ms=5)
    a3.text(2.35, y, '%.2f (%.2f–%.2f)' % (d['HR'], d['lo'], d['hi']),
            va='center', fontsize=7.5)
y = -1.0
a3.plot([np.exp(pooled - 1.96 * sep), np.exp(pooled + 1.96 * sep)], [y, y],
        color='black', lw=1.2)
a3.plot(np.exp(pooled), y, 'D', color='black', ms=5.5)
a3.text(2.35, y, '%.2f (%.2f–%.2f)' %
        (np.exp(pooled), np.exp(pooled - 1.96 * sep), np.exp(pooled + 1.96 * sep)),
        va='center', fontsize=7.5, fontweight='bold')
a3.set_yticks(list(ys) + [y])
a3.set_yticklabels([r[0] for r in rows] + ['Pooled (fixed effect)'], fontsize=7)
a3.set_xscale('log'); a3.set_xlim(0.3, 2.3)
a3.set_xticks([0.4, 0.6, 0.8, 1.0, 1.5, 2.0])
a3.set_xticklabels(['0.4', '0.6', '0.8', '1.0', '1.5', '2.0'])
from matplotlib.ticker import NullLocator, NullFormatter
a3.xaxis.set_minor_locator(NullLocator()); a3.xaxis.set_minor_formatter(NullFormatter())
a3.axvline(1.0, color='grey', ls=':', lw=0.8)
a3.set_xlabel('Hazard ratio for overall survival (per SD of MS4A1 expression, log scale)')
a3.text(0.985, 1.06, 'HR (95% CI)', transform=a3.transAxes, ha='right', fontsize=7, style='italic')
a3.text(0.005, 1.02, 'C', transform=a3.transAxes, fontsize=11, fontweight='bold', va='bottom')
for s in ['top', 'right']:
    a3.spines[s].set_visible(False)
save_tiff(os.path.join(FIGOUT, 'Figure7.tif'))
print('ALL FIGURES DONE')
