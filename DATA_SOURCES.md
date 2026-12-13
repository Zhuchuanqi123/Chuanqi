# Data sources

All primary data are public and de-identified. They are **not redistributed** in
this archive. Download them from the sources below and set `MT_DATA`, `MT_RAW`
and `MT_GEO` as described in `README.md`.

## TCGA-LUAD (discovery cohort)

- Portal: Genomic Data Commons, https://portal.gdc.cancer.gov
- Project: `TCGA-LUAD`
- Assays used: RNA-seq (STAR - Counts, transcript per million) and clinical
  annotation (age, sex, pathological stage, T/N/M category, vital status,
  days to death / last follow-up).
- Access: open tier, no dbGaP authorisation required for these files.
- Release handling in the manuscript: after removal of duplicated aliquots and
  of samples without matched clinical annotation, 500 primary tumour and
  59 normal samples were used for expression and differential-expression
  analyses; the survival analysis set is 482 patients with 177 deaths. The
  unfiltered release contains 514 tumour and 58 normal samples, which is why
  some earlier outputs carry 504 or 514 labels.
- Expression scale: log2(TPM + 1); returned to linear TPM before deconvolution.

## GEO validation cohorts

| Accession | Platform | Samples used | Deaths | Survival fields |
|-----------|----------|--------------|--------|-----------------|
| GSE31210  | GPL570 (Affymetrix HG-U133 Plus 2.0) | 204 (after applying the series exclusion flag to 226 stage I-II tumours) | 30 | `days before death/censor`, `death` |
| GSE68465  | GPL96 (Affymetrix HG-U133A) | 442 LUAD (440 with pT for the multivariable model) | 236 (235 in the multivariable model) | `months_to_last_contact_or_death`, `vital_status` |

Probe selection: the probe annotated to `MS4A1` with the highest mean intensity
was retained; intensities were log2-transformed and analysed per SD.

Download via GEO: https://www.ncbi.nlm.nih.gov/geo/query/acc.cgi?acc=GSE31210 et seq.
Platform annotation files `GPL570.annot.gz` and `GPL96.annot.gz` are also needed
by `02_figures/rebuild_figures_v3.py`.

## Derived table expected by the scripts (`MT_DATA`)

Produced by the upstream pipeline (`a1_prepare.py`, `a2_cox.py`, `a3_geo.py`,
`a4_prep_quantiseq.py`, `a5_quantiseq.py`, `a6_extra.py` in the original working
directory, not included here). Key columns:

- `tcga_luad_scored.csv` (one row per patient, n = 482): `MS4A1`, `MS4A1_z`,
  `MS4A1_high`, `age10`, `male`, `stage_n`, `T`, `N`, `M`, `stage`, `dead`,
  `OS_time_days`, `B_score`, `M1_score`, `M2_score`, `TLS_score`.
- `tcga_luad_analysis.csv` (n = 500 tumours): expression matrix used for the
  tumour-versus-normal comparison.
- `tcga_normal_ms4a1.csv` (n = 59): normal-tissue `MS4A1`.
- `quantiseq_fractions.csv` (n = 482 × 10): quanTIseq TIL10 fractions.
- `table_immune_assoc.csv`: Table 3 source (Spearman, partial, CLR statistics).
- `results_tcga.json`, `results_geo.json`: Cox model coefficients per cohort.

`tcga_luad_scored.csv` is individual-level and is blocked by `.gitignore`; it must
be regenerated from the public portals using the pipeline above.

## Notes on reproducibility limits

- The ESTIMATE ImmuneScore/StromalScore values for the pre-filter cohort were not
  archived, so Figure 1 cannot be regenerated on the final analysis set. It is
  reported as descriptive only.
- The GeneCards manganese metabolism-related gene list (3,084 genes) was obtained
  by keyword search; query terms, version, access date and relevance-score cutoff
  were not recorded.
