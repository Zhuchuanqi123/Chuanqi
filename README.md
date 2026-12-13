# Analysis code for "MS4A1 Expression Reflects B-Cell Infiltration and Is Associated
# with Favorable Prognosis Independently of Clinicopathological Factors in Lung
# Adenocarcinoma"

This archive contains the reproducible part of the analysis reported in the
manuscript: multivariable Cox models, quanTIseq-based immune deconvolution,
partial and compositional (centered log-ratio) correlations, Benjamini-Hochberg
FDR control, fixed- and random-effect meta-analysis, incremental discrimination
(delta C-index, bootstrap CI, likelihood-ratio test), and the code that
regenerates all seven figures and the submission documents.

The exploratory gene-nomination pipeline (ESTIMATE-based differential expression →
protein-protein interaction network → LASSO → univariable Cox) was run in R/Cytoscape
during the original project. Several of its parameters were not archived; this is
stated explicitly in the Materials and Methods and in the Discussion of the
manuscript. This archive therefore does **not** claim to reproduce that pipeline.
It reproduces everything from the archived per-patient tables onwards.

## Contents

```
Code/
├── 01_stats/     compute_v3_stats.py   delta C-index, LR test, BH q, meta-analysis
├── 02_figures/   rebuild_figures_v3.py Figures 1-7 at 300 dpi, 85/180 mm
├── 03_build/     build_v3_manuscript.py, build_v3_deliverables.py
└── outputs/      v3_stats.json, Table3_qvalues.csv  (archived results)
```

Documents produced by `03_build` (manuscript, tables, captions, cover letter,
scope statement, checklist) live one level above `Code/`, in the submission folder.

## Environment

Python 3.13. Pinned versions used for the reported results:

```
pandas==2.3.3
numpy==2.5.2
scipy==1.18.1
lifelines==0.30.3
matplotlib==3.11.2
python-docx==1.2.0
pillow==12.3.0
```

Install with `pip install -r requirements.txt`.

## Inputs (not redistributed)

Primary data are public and must be downloaded by the user; they are not
included here because of size and because TCGA/GEO redistribution terms differ
from the code licence. See `DATA_SOURCES.md` for accessions, download route and
the derived tables each script expects.

Set these environment variables to point at your local copies:

| Variable  | Used by                | Contents |
|-----------|------------------------|----------|
| `MT_DATA` | 01_stats, 02_figures   | `tcga_luad_scored.csv`, `tcga_luad_analysis.csv`, `tcga_normal_ms4a1.csv`, `quantiseq_fractions.csv`, `table_immune_assoc.csv`, `results_tcga.json`, `results_geo.json` |
| `MT_RAW`  | 02_figures (Figs 1-4)  | original high-resolution composite TIFFs `Figure1.tif` … `Figure4.tif` |
| `MT_GEO`  | 02_figures (Fig 7)     | `GSE31210_series_matrix.txt.gz`, `GSE68465_series_matrix.txt.gz`, `GPL570.annot.gz`, `GPL96.annot.gz` |

If unset, the scripts fall back to `Code/_data`, `Code/_raw` and `Code/_geo`.

## Run order

```bash
export MT_DATA=/path/to/analysis
export MT_RAW=/path/to/original/figures
export MT_GEO=/path/to/geo

python 01_stats/compute_v3_stats.py      # -> outputs/v3_stats.json, outputs/Table3_qvalues.csv
python 02_figures/rebuild_figures_v3.py  # -> ../Figures/Figure1.tif ... Figure7.tif
python 03_build/build_v3_manuscript.py   # -> ../Manuscript_v3.docx
python 03_build/build_v3_deliverables.py # -> ../Tables_v3.docx, ../Cover_Letter_v3.docx, ...
```

`01_stats` uses 400 bootstrap resamples for the delta C-index interval with
`numpy.random.default_rng(20261213)`; the reported 95% CI is
−0.005 to 0.040 and the point estimate 0.011.

## Key reported values (for cross-checking a rerun)

```
n = 482, events = 177
C_baseline = 0.6732   C_full = 0.6843   delta_C = 0.0112
delta_C bootstrap 95% CI = [-0.00536, 0.04044]
likelihood-ratio chi2 = 15.99 (1 df), P = 6.38e-05
pooled multivariable HR = 0.779 (0.686-0.884), Q = 1.158, I2 = 0%, tau2 = 0
```

See `outputs/v3_stats.json` for the machine-readable record.

## What is deliberately not here

- Individual-level TCGA or GEO expression and survival matrices, and the
  per-patient derived table `tcga_luad_scored.csv`. These are redistributed only
  through the original data portals; `.gitignore` blocks them by name.
- The un-archived parameters of the exploratory nomination pipeline (GeneCards
  query terms and version, differential-expression thresholds, STRING confidence
  cutoff, the binary endpoint of the binomial LASSO, lambda rule, CV folds).

## Citation

See `CITATION.cff`. Please cite the archived release DOI and the manuscript.
