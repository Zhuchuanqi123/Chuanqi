# -*- coding: utf-8 -*-
"""Build the Frontiers in Immunology v3 manuscript (journal-format docx).

v3 responds to the editorial review report: unified analysis set, corrected
panel mapping and figure captions, reproducible statistics, FDR, incremental
value, rewritten introduction framwork, and Frontiers end-matter order.
"""
import os, re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Resolve the submission folder from this file's location:
#   <repo>/Code/03_build/this_file -> <repo>/Code -> <repo>
HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
OUT = os.path.join(REPO, 'Manuscript_v3.docx')

TITLE = ('MS4A1 Expression Reflects B-Cell Infiltration and Is Associated with '
         'Favorable Prognosis Independently of Clinicopathological Factors in '
         'Lung Adenocarcinoma')
RUNNING = 'MS4A1 marks B-cell-rich LUAD'

# --------------------------------------------------------------- docx helpers
def setup(doc):
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.5)
    s.top_margin = s.bottom_margin = Cm(2.5)
    st = doc.styles['Normal']
    st.font.name = 'Times New Roman'
    st.font.size = Pt(11)
    st._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(6)


def P(doc, text='', size=11, bold=False, italic=False, align='left',
      before=0, after=6, indent=None, spacing=1.5, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = spacing
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    if keep:
        p.paragraph_format.keep_with_next = True
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'justify':
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent is not None:
        p.paragraph_format.first_line_indent = Cm(indent)
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    return p


def H(doc, text, level=1):
    p = doc.add_paragraph(style='Heading %d' % level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.3
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13 if level == 1 else 11.5)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def rich(doc, chunks, **kw):
    """chunks: list of (text, bold, italic)"""
    p = P(doc, '', **kw)
    for t, b, i in chunks:
        r = p.add_run(t)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(kw.get('size', 11))
        r.bold, r.italic = b, i
    return p


def set_cell_border(cell, edge, sz=6, val='single'):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders'); tcPr.append(borders)
    e = OxmlElement('w:' + edge)
    e.set(qn('w:val'), val); e.set(qn('w:sz'), str(sz))
    e.set(qn('w:color'), '000000')
    borders.append(e)


def three_line_table(doc, header, rows, font=8.5, widths=None):
    """SCI three-line table: top rule, header rule, bottom rule; no verticals."""
    t = doc.add_table(rows=1, cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    tblPr = t._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'bottom'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '8')
        e.set(qn('w:color'), '000000'); borders.append(e)
    for edge in ('left', 'right', 'insideV', 'insideH'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'nil'); borders.append(e)
    tblPr.append(borders)
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        c.text = ''
        r = c.paragraphs[0].add_run(h)
        r.font.name = 'Times New Roman'; r.font.size = Pt(font); r.bold = True
        c.paragraphs[0].paragraph_format.space_after = Pt(2)
        c.paragraphs[0].paragraph_format.line_spacing = 1.05
        set_cell_border(c, 'bottom', 6)
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = ''
            r = cells[j].paragraphs[0].add_run(str(v))
            r.font.name = 'Times New Roman'; r.font.size = Pt(font)
            cells[j].paragraphs[0].paragraph_format.space_after = Pt(2)
            cells[j].paragraphs[0].paragraph_format.line_spacing = 1.05
    for c in t.rows[-1].cells:
        set_cell_border(c, 'bottom', 8)
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    return t


# --------------------------------------------------------------- TEXT BLOCKS
ABSTRACT = [
 ('Background', 'Gene-set screening against metabolism-derived lists commonly nominates '
  'prognostic candidates in lung adenocarcinoma (LUAD), but whether a nominated gene carries '
  'information beyond stage and immune composition is rarely tested. We evaluated MS4A1, a '
  'candidate from manganese metabolism-related screening.'),
 ('Methods', 'TCGA-LUAD RNA-seq data (500 tumors, 59 normal samples; 482 patients with survival '
  'annotation) were analyzed. ESTIMATE scores defined differential expression; genes were '
  'intersected with a GeneCards manganese set and narrowed by protein\u2013protein interaction '
  'network, LASSO and univariable Cox regression. MS4A1 was evaluated by multivariable Cox '
  'models and in two external cohorts (GSE31210, n = 204; GSE68465, n = 442). Immune fractions '
  'were estimated with CIBERSORT and quanTIseq; associations were tested by Spearman and partial '
  'correlation with centered log-ratio sensitivity analysis. Benjamini\u2013Hochberg FDR controlled '
  'multiple testing; incremental discrimination was quantified by change in C-index with '
  'bootstrap CI and a likelihood-ratio test.'),
 ('Results', 'The screening yielded 111 manganese metabolism-related differentially expressed '
  'genes and two core genes (CCR2, MS4A1). Higher MS4A1 was associated with longer survival '
  'after adjustment for age, sex, stage and T/N categories (HR per SD 0.74, 95% CI 0.61\u20130.89) '
  'and directionally in both external cohorts (0.67, 0.40\u20131.12; 0.83, 0.70\u20131.00); the '
  'pooled HR was 0.78 (0.69\u20130.88; no detectable heterogeneity). Change in C-index was 0.011 '
  '(95% CI \u22120.005 to 0.040). MS4A1 correlated with B cells (\u03c1 = 0.64) and M1 macrophages '
  '(\u03c1 = 0.32); after centered log-ratio transformation the B-cell-adjusted M1 association '
  'was \u03c1 = 0.08 (P = 0.10, q = 0.17). The B-cell-adjusted M2 association was \u03c1 = 0.11 '
  '(P = 0.013, q = 0.027) on raw fractions, \u03c1 = \u22120.04 (P = 0.43) after transformation.'),
 ('Conclusion', 'MS4A1 expression largely reflects B-cell infiltration and is associated with '
  'favorable prognosis independently of clinicopathological factors and estimated immune '
  'fractions. The association was directionally consistent but not individually significant in '
  'either external cohort; incremental discrimination was small. The previously reported link '
  'with M1 macrophage polarization was not robust to compositional adjustment; MS4A1 is best '
  'interpreted as a marker of immune contexture.'),
]

INTRODUCTION = [
 'Lung cancer remains the leading cause of cancer-related mortality worldwide, and lung '
 'adenocarcinoma (LUAD) is its most frequent histological subtype, accounting for approximately '
 '40% of cases (1). Despite targeted therapy and immunotherapy, 5-year survival is approximately '
 '20% (2). Prognostic stratification in LUAD still rests largely on pathological stage, and '
 'transcriptomic markers proposed to refine it have seldom been evaluated against the cellular '
 'composition of the tumor in which they are measured.',

 'Screening tumor transcriptomes against curated, metabolism- or function-derived gene sets is a '
 'common route to nominating prognostic candidates in LUAD. The usual output is a short list of '
 '"core genes" supported by differential expression, network centrality and penalized regression. '
 'What is rarely tested is whether a nominated gene carries information beyond stage and beyond '
 'the immune and stromal admixture that generates its expression signal. Reporting standards for '
 'prediction models and for tumor-marker prognostic studies require the development set, the '
 'adjustment variables and the validation structure to be stated explicitly (3, 4); a nomination '
 'pipeline applied and evaluated on the same samples, without an independent evaluation set, is '
 'exploratory by definition.',

 'The tumor microenvironment comprises malignant, immune and stromal populations whose '
 'interactions shape progression and treatment response (33). Within it, B cells and tertiary '
 'lymphoid structures (TLS) are the immune feature most relevant to that question. In melanoma, '
 'soft-tissue sarcoma and renal cell carcinoma, B-cell-rich tumors and TLS were associated with '
 'response to immune checkpoint blockade and with survival (5\u20137), and subsequent reviews placed '
 'B cells within the broader immunotherapy-response framework (8, 9, 37, 41). In non-small cell lung '
 'cancer, TLS density and maturation state have been associated with prognosis in several recent '
 'series (10, 11). These observations make B-cell content a plausible confounder, rather than a '
 'mechanism, for any transcript expressed by B-lineage cells.',

 'MS4A1 encodes CD20, a membrane protein expressed predominantly by B lymphocytes and an '
 'established therapeutic target in B-cell malignancies (12, 13); CD20 also participates in '
 'B-cell receptor-dependent calcium signaling and in maintaining the resting B-cell state (14). In '
 'bulk LUAD tissue, MS4A1 transcript abundance is therefore expected to track B-cell infiltration '
 'rather than a tumor-cell-intrinsic program.',

 'The candidate examined here was nominated by screening against a manganese metabolism-related '
 'gene set compiled from GeneCards (3,084 genes). Manganese is a cofactor for enzymes including '
 'SOD2 and activates cGAS\u2013STING signaling in preclinical models (15\u201318), which motivated the '
 'original screen; the set was defined by keyword search, however, and has low biological '
 'specificity. We therefore treat the screen as a nomination device rather than a mechanistic '
 'hypothesis. The present study asks a narrower question: does the leading candidate carry '
 'prognostic information independent of clinicopathological factors and of estimated immune cell '
 'fractions, is the association directionally consistent in external cohorts, and do its '
 'immunological associations survive adjustment for B-cell content and for the compositional '
 'nature of cell fractions? We also report a disconfirming result: the association between MS4A1 '
 'and M1 macrophage polarization suggested by our earlier analysis of the same data is not robust.',
]

METHODS = [
 ('Data sources and preprocessing',
  ['LUAD RNA-seq data and clinical annotation were obtained from the TCGA Genomic Data Commons '
   'portal (https://portal.gdc.cancer.gov). Ensembl identifiers were mapped to gene symbols and '
   'only protein-coding genes were retained. After removal of duplicated aliquots and of samples '
   'without matched clinical annotation, 500 primary tumor and 59 normal samples were retained for '
   'the expression and differential-expression analyses; the corresponding filters account for the '
   'difference from the 514 tumor and 58 normal samples in the unfiltered release. Expression '
   'values are log2(TPM + 1) and were returned to the linear scale for deconvolution. Clinical '
   'variables (age, sex, pathological stage, T, N and M categories, vital status, follow-up time) '
   'came from the GDC clinical files. Overall survival was measured from diagnosis to death or '
   'last follow-up. The complete-case survival set comprised 482 patients with 177 deaths; '
   'covariate availability is reported for each model below.',
   'All data used are publicly available and de-identified. TCGA-LUAD was accessed through the GDC '
   'data portal and GSE31210 and GSE68465 through the Gene Expression Omnibus '
   '(https://www.ncbi.nlm.nih.gov/geo). In accordance with institutional policy and applicable '
   'regulations, no ethics approval or participant consent was required for the analysis of these '
   'public de-identified datasets.']),

 ('ESTIMATE-based differential expression and the exploratory nomination pipeline',
  ['ImmuneScore and StromalScore were computed with the ESTIMATE algorithm (19) from the linear '
   'TPM matrix of the 500 tumor samples, and tumors were split at the median of each score. '
   'Differential expression between high- and low-score groups produced 1,307 genes for '
   'ImmuneScore (727 upregulated, 580 downregulated) and 1,078 for StromalScore (604 upregulated, '
   '474 downregulated); the overlap comprised 250 commonly upregulated and 315 commonly '
   'downregulated genes. Intersection with the 3,084 GeneCards manganese metabolism-related genes '
   'gave 111 manganese metabolism-related differentially expressed genes (MRDEGs).',
   'The MRDEGs were then passed through a protein\u2013protein interaction network constructed with '
   'STRING and visualized in Cytoscape, LASSO feature selection (glmnet, binomial family, as '
   'indicated by the binomial deviance cross-validation plot in Figure 3C), and univariable Cox '
   'regression. The network-based candidate set comprised 41 genes, the LASSO set 13 genes, and '
   'their overlap three genes (CCR2, MS4A1, SLC6A4); CCR2 and MS4A1 met the univariable Cox '
   'threshold of P < 0.05 and were designated candidate core genes (MMCGs).',
   'This nomination chain was performed in the exploratory stage of the project and is reported '
   'here as such. The GeneCards query terms, version, access date, species filter and relevance-'
   'score cutoff; the differential-expression tool, fold-change and adjusted-P thresholds and '
   'multiple-testing method; the STRING version, confidence cutoff and handling of isolated nodes; '
   'the cytoHubba ranking algorithm and cutoff; the binary endpoint used for the binomial LASSO; '
   'and the \u03bb selection rule, cross-validation folds and random seed were not archived with the '
   'analysis files. We therefore do not present the pipeline as a reproducible prediction model '
   'and report no performance estimate for it. The entire chain (differential expression \u2192 PPI '
   '\u2192 LASSO \u2192 Cox) was applied to the same TCGA-LUAD samples, with no training/validation '
   'split or nested cross-validation; the two external cohorts validate the prognostic association '
   'of MS4A1 alone, not the nomination procedure. The reproducible part of the analysis (Cox '
   'models, quanTIseq deconvolution, partial and compositional correlations, FDR control, '
   'meta-analysis, incremental discrimination and all figures regenerated for this version) is '
   'supplied as versioned Python scripts in the Code folder accompanying the submission.']),

 ('Functional enrichment (descriptive only)',
  ['GO and KEGG enrichment of the two MMCGs was performed with the R packages clusterProfiler, '
   'enrichplot and ggplot2. Because the input gene list contains two genes, each GO and KEGG term '
   'is supported by one or two genes and the output is a restatement of the input annotation; it is '
   'reported as a descriptive check only and is not used for mechanistic inference. Figure 4A uses '
   'nominal P values and Figure 4B adjusted P values, with the color scale reaching 0.060; the '
   'background gene set and the adjustment method used by the original enrichment run were not '
   'archived. Exact gene counts per term are given in the figure caption.']),

 ('Immune fraction estimation',
  ['CIBERSORT (LM22 signature, 100 permutations) (20) was applied to linear, non-log expression '
   'values to estimate 22 immune cell types; the original CIBERSORT output is reported for '
   'comparison in Supplementary Table S1, and the per-sample global CIBERSORT P value was used as '
   'reported in the original analysis. Fractions were independently re-estimated with quanTIseq '
   '(TIL10 signature, constrained least squares) (21) applied to linear TPM values of the 482 '
   'patients in the survival set; quanTIseq returns ten fractions that sum to less than one, so '
   'they are relative to the measured immune compartment. Zeros and near-zeros were clipped at '
   '1 \u00d7 10\u207b\u2076 before log-ratio transformation. The two deconvolution approaches are known '
   'to disagree for macrophage subsets (22).',
   'Because cell fractions are compositional, a centered log-ratio (CLR) transformation was applied '
   'as a sensitivity analysis: CLR(x) = log(x) \u2212 mean[log(x)] across the ten fractions within '
   'each sample, following the Aitchison log-ratio geometry (23, 24). CLR removes the effect of '
   'total composition but does not by itself establish absolute cell abundances. Partial Spearman '
   'correlation was computed on rank-transformed variables by regressing the ranks of each '
   'fraction and of MS4A1 on the ranks of the B-cell fraction and correlating the residuals; '
   'P values used the Fisher z transformation with \u221a(n \u2212 4), n = 482. The "CLR partial \u03c1" '
   'column of Table 3 refers to partial Spearman correlation of CLR-transformed fractions, not to '
   'the raw CLR correlation.']),

 ('Survival analysis and prespecified models',
  ['MS4A1 was analyzed as a continuous variable scaled per 1 SD of its expression and, for '
   'Kaplan\u2013Meier curves, dichotomized at the cohort median. The prespecified primary model was '
   'the multivariable Cox model adjusted for age (per 10 years), sex, pathological stage (ordinal '
   'I\u2013IV), T category and N category (Model 2; n = 364, 118 deaths). Two sensitivity models were '
   'specified: Model 1 restricted adjustment to age, sex and stage (n = 482, 177 deaths; the '
   'largest complete-case set), and Model 3 added M category among patients with recorded M status '
   '(n = 263, 96 deaths). Model 3 is exploratory because only 96 deaths support six parameters '
   '(approximately 16 events per variable) and M1 stage was rare. Complete-case analysis excluded '
   '24.5% of patients for Model 2 and 45.4% for Model 3; missingness in T, N and M categories '
   'was handled by deletion, not imputation, and no missingness-mechanism analysis or multiple '
   'imputation was performed. The proportional hazards assumption was assessed with scaled '
   'Schoenfeld residuals (P = 0.06 for MS4A1 in the primary model). Hazard ratios are reported '
   'with 95% confidence intervals.']),

 ('External cohorts and meta-analysis',
  ['Two independent LUAD series with genome-wide expression and survival annotation were used: '
   'GSE31210 (GPL570; 226 stage I\u2013II tumors, of which 22 were excluded per the series '
   'annotation, leaving 204 with 30 deaths) (25) and GSE68465 (GPL96; 442 LUAD, 236 deaths) (26). '
   'The probe annotated to MS4A1 with the highest mean intensity was selected; intensities were '
   'log2-transformed and MS4A1 analyzed per SD with Cox models adjusted for the covariates '
   'available in each series (age, sex and stage in GSE31210; age, sex and pT category in '
   'GSE68465). Multivariable hazard ratios were pooled with an inverse-variance fixed-effect '
   'model; heterogeneity was quantified with Cochran\'s Q and I\u00b2 and a DerSimonian\u2013Laird '
   'random-effects model was fitted as a sensitivity analysis. Because the SD of MS4A1 differs '
   'between RNA-seq and the two microarray platforms, and covariate sets differ between cohorts, '
   '"per SD" is not the same biological quantity in each series; with three studies Cochran\'s Q '
   'has low power, so I\u00b2 = 0% is reported as no detectable heterogeneity.']),

 ('Multiple testing, incremental value and reproducibility',
  ['The prespecified analyses were the three TCGA Cox models and the two external cohort '
   'validations. All immune-fraction correlations, enrichment output, clinicopathological group '
   'comparisons and TLS/co-expression correlations are exploratory. Benjamini\u2013Hochberg FDR was '
   'applied within each exploratory family: the 12 quanTIseq tests in Table 3 (four statistics '
   'for three cell populations), the four scatter plots in Figure 6, the ten group comparisons in '
   'Figure 6E, and the four Kruskal\u2013Wallis tests in Figure 5C\u2013F; q values are reported '
   'alongside nominal P values. FDR rather than Bonferroni was chosen because the tests are '
   'correlated and the aim was to control the expected proportion of false positives among '
   'exploratory findings without eliminating modest signals.',
   'Incremental discrimination was quantified by the change in Harrell\'s concordance index '
   'between a baseline model (age, sex, stage) and the same model plus MS4A1_z, with a 95% '
   'confidence interval from 400 bootstrap resamples (seed 20261213) and a likelihood-ratio test '
   'for nested Cox models. Analyses were performed in Python 3.13 (lifelines 0.30, scipy, '
   'pandas, matplotlib) and R 4.4.3; the reproducible Python scripts, their output tables and '
   'the figure-generation code are supplied in the Code folder. Reporting was checked against '
   'TRIPOD+AI (3) and REMARK (4), and the corresponding checklist is supplied as supplementary '
   'material. No time-dependent AUC(t), calibration assessment or decision-curve analysis was '
   'performed, and no comparison against published B-cell or TLS signatures was attempted.']),
]

RESULTS = [
 ('ESTIMATE scores and overall survival',
  ['Kaplan\u2013Meier analysis of the pre-filter ESTIMATE cohort (n = 504 patients with survival '
   'annotation; Figure 1) showed longer overall survival in the high-score groups: ImmuneScore '
   '(A, P = 0.014), StromalScore (B, P = 0.016) and ESTIMATEScore (C, P = 0.010), all by the '
   'log-rank test. This figure is retained as a descriptive illustration of the score-based '
   'stratification used to define differential expression; it was generated before the final '
   'survival set was assembled and is not part of the n = 482 prognostic analyses.']),

 ('Exploratory nomination of candidate core genes',
  ['Differential expression, overlap and gene-set intersection are summarized in Figure 2, and '
   'the subsequent network, LASSO, overlap and Cox steps in Figure 3. The 111 MRDEGs yielded a '
   '41-gene network candidate set and a 13-gene LASSO set, overlapping in CCR2, MS4A1 and '
   'SLC6A4; univariable Cox analysis retained CCR2 and MS4A1 at P < 0.05 (Figure 3E). '
   'SLC6A4 did not meet the threshold. These counts are descriptive of the archived exploratory '
   'pipeline; the parameters of that pipeline are stated as unavailable in Materials and Methods, '
   'and no model performance is claimed.']),

 ('Descriptive enrichment output',
  ['GO and KEGG enrichment was run on the two MMCGs. GO terms (humoral immune response, lymphocyte '
   'proliferation, chemokine receptor activity, membrane microdomain and related terms) and KEGG '
   'terms (cytokine\u2013cytokine receptor interaction, chemokine signaling, hematopoietic cell '
   'lineage, viral protein interaction with cytokine and cytokine receptor) each contain one or '
   'two input genes (Figure 4). With an input list of two genes these terms restate the annotation '
   'of CCR2 and MS4A1; the results are reported descriptively and are not interpreted as evidence '
   'of a shared biological mechanism.']),

 ('Clinicopathological and prognostic associations of MS4A1',
  ['MS4A1 expression was higher in tumor than in normal tissue (median 1.71 vs \u22120.28 log2 TPM; '
   'Mann\u2013Whitney P = 7.4 \u00d7 10\u207b\u2077; 500 tumors, 59 normal samples; Figure 5A). In the '
   'final survival set, the high-expression group had longer overall survival (log-rank '
   'P = 2.6 \u00d7 10\u207b\u2074; n = 482, 177 deaths; 3-year survival 70.6% vs 51.6%; 5-year survival '
   '47.1% vs 30.1%; Figure 5B). Expression differed across T category (Kruskal\u2013Wallis '
   'P = 5.5 \u00d7 10\u207b\u2079, q = 2.2 \u00d7 10\u207b\u2078), N category (P = 0.0033, q = 0.0044), M '
   'category (P = 0.096, q = 0.096) and pathological stage (P = 3.0 \u00d7 10\u207b\u2074, '
   'q = 6.0 \u00d7 10\u207b\u2074; Figures 5C\u2013F). High expression was more frequent in women '
   '(P < 0.001; Table 1).',
   'In univariable Cox analysis, each SD increase in MS4A1 was associated with a lower hazard of '
   'death (HR 0.70, 95% CI 0.60\u20130.81, P = 2.0 \u00d7 10\u207b\u2076); the high-expression group had '
   'HR 0.57 (0.42\u20130.77, P = 3.1 \u00d7 10\u207b\u2074). In the prespecified primary model (Model 2, '
   'n = 364, 118 deaths), MS4A1 remained associated with survival (HR 0.74, 0.61\u20130.89, '
   'P = 0.002) alongside stage (HR 1.44, 1.09\u20131.90, P = 0.010). Model 1 (n = 482) gave HR 0.73 '
   '(0.63\u20130.85, P = 5.1 \u00d7 10\u207b\u2075) and Model 3 (n = 263) HR 0.69 (0.56\u20130.86, '
   'P = 6.6 \u00d7 10\u207b\u2074); the M-category term in Model 3 was imprecise (HR 0.81, 0.26\u20132.51, '
   'P = 0.71) and this model is treated as exploratory (Table 2).']),

 ('Incremental prognostic value',
  ['Adding MS4A1 to the baseline model (age, sex, stage) increased the concordance index from '
   '0.673 to 0.684, a change of 0.011 (bootstrap 95% CI \u22120.005 to 0.040, 400 resamples); the '
   'interval includes zero. The likelihood-ratio test for the nested models was significant '
   '(\u03c7\u00b2 = 15.99, 1 df, P = 6.4 \u00d7 10\u207b\u2075), indicating improved model fit that does not '
   'by itself establish useful individual-level discrimination. No calibration or decision-curve '
   'analysis was performed.']),

 ('Immune fractions, B-cell adjustment and compositional analysis',
  ['In the original CIBERSORT output, MS4A1 correlated with memory B cells (\u03c1 = 0.40, '
   'P = 1.4 \u00d7 10\u207b\u00b2\u00b9), naive B cells (\u03c1 = 0.21, P = 1.3 \u00d7 10\u207b\u2076), M1 macrophages '
   '(\u03c1 = 0.25, P = 1.6 \u00d7 10\u207b\u2078) and M2 macrophages (\u03c1 = \u22120.21, P = 2.3 \u00d7 10\u207b\u2076; '
   'Supplementary Table S1). Re-estimation with quanTIseq on the same 482 patients (Figure 6, '
   'Table 3) gave \u03c1 = 0.64 (P = 2.4 \u00d7 10\u207b\u2075\u2077, q = 1.4 \u00d7 10\u207b\u2075\u2076) for B cells, '
   '\u03c1 = 0.32 (P = 1.4 \u00d7 10\u207b\u00b9\u00b2, q = 5.8 \u00d7 10\u207b\u00b9\u00b2) for M1 and \u03c1 = 0.04 '
   '(P = 0.44, q = 0.59) for M2 macrophages; the B-cell and M1 fractions were essentially '
   'uncorrelated with each other (\u03c1 = 0.01). MS4A1 also correlated with CD8 T cells '
   '(\u03c1 = 0.29, P = 6.0 \u00d7 10\u207b\u00b9\u00b9, q < 1 \u00d7 10\u207b\u00b9\u2070; Figure 6D). High- and '
   'low-expression groups differed in eight of the ten quanTIseq fractions after BH correction '
   'at q < 0.05 (Figure 6E).',
   'After controlling for the B-cell fraction, the M1 association was not attenuated (\u03c1 = 0.40, '
   'P < 1 \u00d7 10\u207b\u00b9\u2075, q < 1 \u00d7 10\u207b\u00b9\u2075). On CLR-transformed fractions, however, the '
   'B-cell-adjusted M1 association fell to \u03c1 = 0.08 (P = 0.10, q = 0.17), and the raw CLR '
   'M1 association to \u03c1 = 0.19. The B-cell CLR correlation itself was \u03c1 = 0.22 '
   '(P = 1.1 \u00d7 10\u207b\u2076, q = 3.3 \u00d7 10\u207b\u2076). The B-cell-adjusted M2 association on raw '
   'fractions was nominally significant and positive (\u03c1 = 0.11, P = 0.013, q = 0.027); after '
   'CLR transformation it was \u03c1 = \u22120.04 (P = 0.43, q = 0.59). This opposite-direction '
   'result is reported in full in Table 3 and is addressed in the Discussion.',
   'Refitting the Cox model with quanTIseq B-cell, M1 and M2 fractions as additional covariates '
   'gave HR 0.69 for MS4A1 (0.58\u20130.82, P = 3.8 \u00d7 10\u207b\u2075; n = 482, 177 deaths), while the '
   'B-cell fraction itself was not associated with survival (HR 1.08 per SD, 0.91\u20131.28, '
   'P = 0.36); a model containing only the B-cell fraction gave HR 0.71 (0.60\u20130.84, '
   'P = 7.9 \u00d7 10\u207b\u2075). Variance inflation factors were not computed for the joint fraction '
   'model, so the independence claim is limited to the adjustment variables listed. MS4A1 '
   'correlated with TLS-associated transcripts (CXCL13 \u03c1 = 0.73; LTB \u03c1 = 0.62; CCL19 '
   '\u03c1 = 0.78; CCR7 \u03c1 = 0.78; all P < 1 \u00d7 10\u207b\u00b9\u00b3; exploratory, no FDR adjustment '
   'across the wider co-expression screen).']),

 ('External cohorts',
  ['In GSE31210 (204 tumors, 30 deaths), higher MS4A1 was associated with a lower hazard in '
   'univariable analysis (HR per SD 0.66, 0.38\u20131.16, P = 0.15) and after adjustment (0.67, '
   '0.40\u20131.12, P = 0.13); the median-dichotomized curves did not differ (log-rank P = 0.294; '
   'Figure 7A). In GSE68465 (442 tumors, 236 deaths), the univariable HR was 0.79 (0.66\u20130.95, '
   'P = 0.012) and the adjusted HR 0.83 (0.70\u20131.00, P = 0.045), while the dichotomized '
   'comparison did not reach significance (log-rank P = 0.075; Figure 7B). Pooling the three '
   'multivariable estimates gave HR 0.78 (0.69\u20130.88, P = 1.1 \u00d7 10\u207b\u2074) with no detectable '
   'heterogeneity (Q = 1.16, I\u00b2 = 0%; Figure 7C); the DerSimonian\u2013Laird random-effects '
   'estimate was identical (\u03c4\u00b2 = 0; HR 0.78, 0.69\u20130.88). Statistical significance of the '
   'summary estimate therefore derives from pooling, not from either external cohort individually '
   '(Table 4).']),
]

DISCUSSION = [
 'We evaluated a gene nominated by manganese metabolism-related screening in LUAD and asked '
 'whether its prognostic and immunological associations withstand adjustment for stage and for '
 'immune cell composition. MS4A1 expression was associated with longer overall survival after '
 'adjustment for age, sex, stage and T/N categories (HR 0.74 per SD, 95% CI 0.61\u20130.89); the '
 'association was directionally consistent in two external cohorts (0.67, 0.40\u20131.12; 0.83, '
 '0.70\u20131.00) and the pooled multivariable estimate was 0.78 (0.69\u20130.88). The immunological '
 'analyses changed the interpretation: MS4A1 tracked B-cell content closely, and the association '
 'with estimated M1 macrophage abundance did not survive compositional adjustment.',

 'The manganese gene set was assembled by keyword search of GeneCards (3,084 genes), a procedure '
 'with low biological specificity, and MS4A1 (CD20) has no established role in manganese '
 'transport, storage or metabolism. Manganese is a cofactor for oxidoreductases including SOD2 and '
 'activates cGAS\u2013STING signaling in preclinical models (15\u201318, 28, 29), which motivated the '
 'screen, but the present analysis provides no functional support for a gene-level link. '
 'Co-expression evidence was weak and partly inconsistent: MS4A1 correlated with SOD2 '
 '(\u03c1 = 0.24, P = 8.0 \u00d7 10\u207b\u2078) and SLC11A1 (\u03c1 = 0.11, P = 0.02), but not with the '
 'manganese transporters SLC39A14 or SLC30A10 (\u03c1 = \u22120.08, P = 0.07 and P = 0.08). We use '
 '"manganese metabolism-related" only to denote membership of a keyword-defined gene set. The '
 'nomination pipeline itself carries a second, distinct limitation: differential expression, PPI '
 'hub selection, LASSO and Cox screening were all performed on the same TCGA-LUAD samples with no '
 'independent evaluation set, so any estimate of its ability to nominate prognostic genes is '
 'optimistically biased, and several parameters were not archived. The external cohorts validate '
 'the MS4A1 association, not the pipeline.',

 'MS4A1 encodes CD20, a B-lineage membrane protein and a validated therapeutic target in B-cell '
 'malignancies (12, 13). In bulk tumor tissue its transcript is expected to reflect B-cell '
 'infiltration, and the data are consistent with that expectation: MS4A1 correlated with CD19 '
 '(\u03c1 = 0.86), CD79B (\u03c1 = 0.83), CD79A (\u03c1 = 0.71), the estimated B-cell fraction '
 '(\u03c1 = 0.64) and TLS-associated transcripts (CCL19 \u03c1 = 0.78; CCR7 \u03c1 = 0.78; CXCL13 '
 '\u03c1 = 0.73; LTB \u03c1 = 0.62). B-cell infiltration and TLS have been associated with favorable '
 'outcome and immunotherapy response across several solid tumors (5\u201311), including recent '
 'NSCLC series (10, 11), and the survival association reported here is consistent with that '
 'literature; in lung squamous cell carcinoma, germinal-center-containing TLS carried the '
 'prognostic signal (30). The present study adds a test of prognostic independence from estimated '
 'immune fractions rather than a new mechanism. The MS4A1 estimate was essentially unchanged when the '
 'B-cell fraction was added to the model (HR 0.71, 0.60\u20130.84), whereas the B-cell fraction '
 'itself was not associated with survival (HR 1.08 per SD, P = 0.36). This pattern suggests that '
 'the transcript captures B-cell abundance more reliably than a deconvolution estimate, rather '
 'than demonstrating a biological effect independent of B cells; bulk data cannot settle that '
 'distinction.',

 'The findings requiring the largest revision concern macrophage polarization. Current '
 'nomenclature guidance recommends describing macrophage activation states by stimulus and '
 'marker expression rather than a rigid M1/M2 dichotomy (27). Macrophage states are functionally '
 'diverse and have been pursued as therapeutic targets (31, 38\u201340); the estimates evaluated here '
 'are deconvolution outputs, not measured states, and we use "M1" and "M2" only as labels of '
 'those outputs. The original CIBERSORT analysis correlated '
 'MS4A1 positively with M1 (\u03c1 = 0.25) and negatively with M2 (\u03c1 = \u22120.21) macrophages, '
 'whereas quanTIseq reproduced the positive M1 association (\u03c1 = 0.32) but not the M2 '
 'association (\u03c1 = 0.04). After CLR transformation the B-cell-adjusted M1 association was '
 '\u03c1 = 0.08 (P = 0.10, q = 0.17) and the M2 association \u03c1 = \u22120.04 (P = 0.43, q = 0.59). '
 'One result runs against our earlier interpretation and is reported explicitly: on raw '
 'quanTIseq fractions, B-cell-adjusted M2 macrophages were positively associated with MS4A1 '
 '(\u03c1 = 0.11, P = 0.013, q = 0.027), which remains significant after FDR correction. The '
 'disappearance of this association after CLR transformation, together with the small effect '
 'size and the documented disagreement between deconvolution methods for macrophage subsets (22), '
 'is most parsimoniously explained by variation in total immune content rather than a shift in '
 'macrophage proportions. A B-cell/macrophage interaction of this kind is also consistent with '
 'the observation in soft tissue sarcoma that an immunosuppressive macrophage profile attenuated '
 'the prognostic benefit of CD20-positive B cells (32). Claims about M1 polarization, or about a '
 'manganese-related macrophage mechanism, should not be based on these data.',

 'The present data do not identify a mechanism linking MS4A1 to macrophage biology. CD20 '
 'participates in calcium flux and intracellular signaling after antibody engagement in B cells '
 '(34) and has been proposed to maintain the resting B-cell state (14); whether comparable '
 'signaling occurs in macrophages is unknown, and the weak correlations with manganese '
 'transporters argue against a direct role. Single-cell and spatial transcriptomic data, '
 'together with co-culture or conditional deletion experiments, would be required to test any '
 'cell-autonomous macrophage signal.',

 'The prognostic association was modest. Each SD increase in MS4A1 corresponded to a 26% lower '
 'hazard in the primary model, and the pooled estimate was 0.78 (0.69\u20130.88); by comparison, '
 'pathological stage carried HR 1.44\u20131.57 per category. Adding MS4A1 to a baseline model '
 'increased the C-index by 0.011 (95% CI \u22120.005 to 0.040), an interval that includes zero, '
 'although the likelihood-ratio test favored the larger model (\u03c7\u00b2 = 15.99, P = 6.4 \u00d7 '
 '10\u207b\u2075). Statistical improvement in fit and small, uncertain gains in discrimination do not '
 'support replacing or substantially refining staging at the individual level. The plausible use '
 'of MS4A1 is as a descriptor of immune contexture: together with TLS-associated transcripts it '
 'identifies B-cell-rich tumors, a subgroup of interest for immune checkpoint blockade. '
 'Prospective evaluation with treatment annotation, calibration and decision-curve analysis '
 'would be needed before any predictive or clinical-utility claim, and comparison against '
 'published B-cell/TLS signatures has not been performed.',

 'Both candidate core genes were associated with survival, and the choice of MS4A1 requires '
 'justification. In the same cohort, CCR2 was associated with longer survival (univariable HR per '
 'SD 0.79, 0.69\u20130.91; adjusted for age, sex and stage 0.77, 0.66\u20130.89), and the two '
 'transcripts correlated (\u03c1 = 0.54). CCR2 is a monocyte and macrophage chemokine receptor '
 'with a direct mechanistic link to the cell type of interest (35), and a study focused on '
 'macrophage biology in LUAD would reasonably prioritize it. We selected MS4A1 because its '
 'survival estimate was larger, because it was more strongly related to the immune contexture the '
 'screening strategy was designed to capture, and because CD20 has an established clinical '
 'pharmacology; the choice was pragmatic rather than mechanistic. The enrichment of both genes in '
 'chemokine receptor activity and lymphocyte proliferation (36) reflects the immune-cell '
 'orientation of the screening procedure rather than a shared manganese-related function.',

 'Several limitations remain. All analyses are observational and retrospective and use bulk '
 'transcriptomes, so associations do not establish causation. No experimental validation was '
 'performed. Immune fractions were estimated rather than measured; the two deconvolution methods '
 'disagreed for M2 macrophages, neither resolves macrophage subsets reliably, and no variance '
 'inflation diagnostics were computed for the joint fraction model. The manganese gene set was '
 'obtained by keyword search and lacks biological specificity, and the exploratory nomination '
 'pipeline was not fully parameterized or archived. Clinical annotation was incomplete: T, N and '
 'M categories were missing for approximately one fifth of cases, M1 stage (distant metastasis) '
 'was rare, complete-case analysis excluded up to 45% of patients in the sensitivity model, and '
 'treatment information was unavailable, leaving residual confounding by therapy and stage '
 'migration. The validation cohorts are microarray series collected before the widespread use of '
 'immunotherapy, which limits generalization to contemporary populations and precludes '
 'treatment-interaction analysis; "per SD" is not comparable across platforms and covariate sets '
 'differed between cohorts. Cell fractions are compositional, and log-ratio transformation '
 'addresses only part of that dependence. Figure 1 retains the pre-filter ESTIMATE cohort '
 '(n = 504) and is descriptive only.',
]

# --------------------------------------------------------------- END MATTER
# Set ARCHIVE_DOI (e.g. export ARCHIVE_DOI=10.5281/zenodo.1234567) once the
# Zenodo release exists; the Data Availability Statement is then emitted with
# the DOI. With no DOI set, a neutral wording is used so that no placeholder
# text ever reaches the submitted manuscript.
ARCHIVE_DOI = os.environ.get('ARCHIVE_DOI', '').strip()
if ARCHIVE_DOI:
    CODE_ARCHIVE_CLAUSE = (' and are archived, with a fixed version, at '
                           'https://doi.org/' + ARCHIVE_DOI)
else:
    CODE_ARCHIVE_CLAUSE = (', and the archived release and its DOI will be '
                           'provided before publication')

DATA_AVAIL = ('The datasets analyzed in this study are publicly available and de-identified. '
              'TCGA-LUAD RNA-seq and clinical data were obtained from the GDC data portal '
              '(https://portal.gdc.cancer.gov); GSE31210 and GSE68465 were obtained from the '
              'Gene Expression Omnibus (https://www.ncbi.nlm.nih.gov/geo). The analysis scripts, '
              'figure-generation code, output tables and the versioned statistics used in this '
              'revision are supplied in the Code folder accompanying the submission'
              + CODE_ARCHIVE_CLAUSE + '.')

ETHICS = ('This study used only publicly available, de-identified data from TCGA and GEO. In '
          'accordance with institutional policy and applicable national regulations, ethics '
          'approval and informed consent were not required. No animal or human experiments were '
          'performed.')

AUTHOR_CONTRIB = ('FDH and RZW: conceptualization, formal analysis, writing \u2013 original draft. '
                  'QH, SZH and JWW: data curation, visualization, validation. JHX and CQZ: '
                  'conceptualization, supervision, funding acquisition, writing \u2013 review and '
                  'editing. All authors read and approved the submitted version and agree to be '
                  'accountable for the work.')

FUNDING = 'This study was supported by the Natural Science Foundation of Fujian Province (grant no. 2026J0012165).'
ACKN = 'Not applicable.'
COI = 'The authors declare that the research was conducted in the absence of any commercial or financial relationships that could be construed as a potential conflict of interest.'

REFERENCES = [
 'Siegel RL, Miller KD, Fuchs HE, Jemal A. Cancer statistics, 2022. CA Cancer J Clin (2022) 72:7\u201333. doi:10.3322/caac.21708',
 'Thai AA, Solomon BJ, Sequist LV, Gainor JF, Heist RS. Lung cancer. Lancet (2021) 398:535\u201354. doi:10.1016/S0140-6736(21)00312-3',
 'Collins GS, Moons KGM, Dhiman P, et al. TRIPOD+AI statement: updated guidance for reporting clinical prediction models that use regression or machine learning methods. BMJ (2024) 385:e078378. doi:10.1136/bmj-2023-078378',
 'Sauerbrei W, Taube SE, McShane LM, Cavenagh MM, Altman DG. Reporting recommendations for tumor marker prognostic studies (REMARK): an abridged explanation and elaboration. J Natl Cancer Inst (2018) 110:803\u2013811. doi:10.1093/jnci/djy088',
 'Helmink BA, Reddy SM, Gao J, et al. B cells and tertiary lymphoid structures promote immunotherapy response. Nature (2020) 577:549\u2013555. doi:10.1038/s41586-019-1922-8',
 'Petitprez F, de Reyni\u00e8s A, Keung EZ, et al. B cells are associated with survival and immunotherapy response in sarcoma. Nature (2020) 577:556\u2013560. doi:10.1038/s41586-019-1906-8',
 'Cabrita R, Lauss M, Sanna A, et al. Tertiary lymphoid structures improve immunotherapy and survival in melanoma. Nature (2020) 577:561\u2013565. doi:10.1038/s41586-019-1914-8',
 'Fridman WH, Petitprez F, Meylan M, et al. B cells and cancer: to B or not to B? J Exp Med (2021) 218:e20200851. doi:10.1084/jem.20200851',
 'Saut\u00e8s-Fridman C, Petitprez F, Calderaro J, Fridman WH. Tertiary lymphoid structures in the era of cancer immunotherapy. Nat Rev Cancer (2019) 19:307\u2013325. doi:10.1038/s41568-019-0144-6',
 'Xin S, Wen S, He P, Zhao Y, Zhao H. Density of tertiary lymphoid structures and their correlation with prognosis in non-small cell lung cancer. Front Immunol (2024) 15:1423775. doi:10.3389/fimmu.2024.1423775',
 'Weng Y, Yuan J, Cui X, et al. The impact of tertiary lymphoid structures on tumor prognosis and the immune microenvironment in non-small cell lung cancer. Sci Rep (2024) 14:16246. doi:10.1038/s41598-024-64980-y',
 'Tedder TF, Engel P. CD20: a regulator of cell-cycle progression of B lymphocytes. Immunol Today (1994) 15:450\u2013454. doi:10.1016/0167-5699(94)90276-3',
 'Maloney DG. Anti-CD20 antibody therapy for B-cell lymphomas. N Engl J Med (2012) 366:2008\u20132016. doi:10.1056/NEJMct1114348',
 'Kl\u00e4sener K, Jellusova J, Andrieux G, et al. CD20 as a gatekeeper of the resting state of human B cells. Proc Natl Acad Sci U S A (2021) 118:e2021342118. doi:10.1073/pnas.2021342118',
 'Chen P, Bornhorst J, Aschner M. Manganese metabolism in humans. Front Biosci (Landmark Ed) (2018) 23:1655\u20131679. doi:10.2741/4665',
 'Wang C, Guan Y, Lv M, et al. Manganese increases the sensitivity of the cGAS-STING pathway for double-stranded DNA and is required for the host defense against DNA viruses. Immunity (2018) 48:675\u2013687.e7. doi:10.1016/j.immuni.2018.03.017',
 'Lv M, Chen M, Zhang R, et al. Manganese is critical for antitumor immune responses via cGAS-STING and improves the efficacy of clinical immunotherapy. Cell Res (2020) 30:966\u2013979. doi:10.1038/s41422-020-00395-4',
 'Lyu X, Li B, Lin Z. Targeting immune checkpoint therapy: the role of manganese in tumor immunotherapy. Cancer Pathog Ther (2026) 4:165\u2013173. doi:10.1016/j.cpt.2025.10.001',
 'Yoshihara K, Shahmoradgoli M, Mart\u00ednez E, et al. Inferring tumour purity and stromal and immune cell admixture from expression data. Nat Commun (2013) 4:2612. doi:10.1038/ncomms3612',
 'Newman AM, Liu CL, Green MR, et al. Robust enumeration of cell subsets from tissue expression profiles. Nat Methods (2015) 12:453\u2013457. doi:10.1038/nmeth.3337',
 'Finotello F, Mayer C, Plattner C, et al. Molecular and pharmacological modulators of the tumor immune contexture revealed by deconvolution of RNA-seq data. Genome Med (2019) 11:34. doi:10.1186/s13073-019-0638-6',
 'Sturm G, Finotello F, Petitprez F, et al. Comprehensive evaluation of transcriptome-based cell-type quantification methods for immuno-oncology. Bioinformatics (2019) 35:i436\u2013i445. doi:10.1093/bioinformatics/btz363',
 'Aitchison J. The Statistical Analysis of Compositional Data. London: Chapman and Hall (1986). doi:10.1007/978-94-009-4109-0',
 'Gloor GB, Macklaim JM, Pawlowsky-Glahn V, Egozcue JJ. Microbiome datasets are compositional: and this is not optional. Front Microbiol (2017) 8:2224. doi:10.3389/fmicb.2017.02224',
 'Okayama H, Kohno T, Ishii Y, et al. Identification of genes upregulated in ALK-positive and EGFR/KRAS/ALK-negative lung adenocarcinomas. Cancer Res (2012) 72:100\u2013111. doi:10.1158/0008-5472.CAN-11-1403',
 "Director's Challenge Consortium for the Molecular Classification of Lung Adenocarcinoma, Shedden K, Taylor JM, et al. Gene expression-based survival prediction in lung adenocarcinoma: a multi-site, blinded validation study. Nat Med (2008) 14:822\u2013827. doi:10.1038/nm.1790",
 'Murray PJ, Allen JE, Biswas SK, et al. Macrophage activation and polarization: nomenclature and experimental guidelines. Immunity (2014) 41:14\u201320. doi:10.1016/j.immuni.2014.06.008',
 'Li L, Yang X. The essential element manganese, oxidative stress, and metabolic diseases: links and interactions. Oxid Med Cell Longev (2018) 2018:7580707. doi:10.1155/2018/7580707',
 'Holley AK, Bakthavatchalu V, Velez-Roman JM, St Clair DK. Manganese superoxide dismutase: guardian of the powerhouse. Int J Mol Sci (2011) 12:7114\u20137162. doi:10.3390/ijms12107114',
 'Silina K, Soltermann A, Attar FM, et al. Germinal centers determine the prognostic relevance of tertiary lymphoid structures and are impaired by corticosteroids in lung squamous cell carcinoma. Cancer Res (2018) 78:1308\u20131320. doi:10.1158/0008-5472.CAN-17-1987',
 'Cassetta L, Pollard JW. Targeting macrophages: therapeutic approaches in cancer. Nat Rev Drug Discov (2018) 17:887\u2013904. doi:10.1038/nrd.2018.169',
 'Tsagozis P, Augsten M, Zhang Y, et al. An immunosuppressive macrophage profile attenuates the prognostic impact of CD20-positive B cells in human soft tissue sarcoma. Cancer Immunol Immunother (2019) 68:927\u2013936. doi:10.1007/s00262-019-02322-y',
 'Hanahan D, Weinberg RA. Hallmarks of cancer: the next generation. Cell (2011) 144:646\u2013674. doi:10.1016/j.cell.2011.02.013',
 'Walshe CA, Beers SA, French RR, et al. Induction of cytosolic calcium flux by CD20 is dependent upon B cell antigen receptor signaling. J Biol Chem (2008) 283:16971\u201316984. doi:10.1074/jbc.M708459200',
 'Li M, Knight DA, Snyder LA, Smyth MJ, Stewart TJ. A role for CCL2 in both tumor progression and immunosurveillance. Oncoimmunology (2013) 2:e25474. doi:10.4161/onci.25474',
 'Nagarsheth N, Wicha MS, Zou W. Chemokines in the cancer microenvironment and their relevance in cancer immunotherapy. Nat Rev Immunol (2017) 17:559\u2013572. doi:10.1038/nri.2017.49',
 'Yuen GJ, Demissie E, Pillai S. B lymphocytes and cancer: a love-hate relationship. Trends Cancer (2016) 2:747\u2013757. doi:10.1016/j.trecan.2016.10.010',
 'Sica A, Mantovani A. Macrophage plasticity and polarization: in vivo veritas. J Clin Invest (2012) 122:787\u2013795. doi:10.1172/JCI59643',
 'Pan Y, Yu Y, Wang X, Zhang T. Tumor-associated macrophages in tumor immunity. Front Immunol (2020) 11:583084. doi:10.3389/fimmu.2020.583084',
 'Noy R, Pollard JW. Tumor-associated macrophages: from mechanisms to therapy. Immunity (2014) 41:49\u201361. doi:10.1016/j.immuni.2014.06.010',
 'Germain C, Gnjatic S, Dieu-Nosjean MC. Tertiary lymphoid structure-associated B cells are key players in anti-tumor immunity. Front Immunol (2015) 6:67. doi:10.3389/fimmu.2015.00067',
]

# --------------------------------------------------------------- TABLES
T1_NOTE = ('Table 1. Clinicopathological characteristics of the TCGA-LUAD survival set (n = 482) '
           'stratified by the median MS4A1 expression. Values are mean \u00b1 SD for age (years) and '
           'n (%) for categorical variables; percentages for T and N categories are computed among '
           'patients with available annotation (T: 192 high, 182 low; N: 185 high, 179 low). '
           'Continuous and ordinal variables were compared with the Mann\u2013Whitney U test and '
           'binary variables with the Fisher exact test; P values are nominal and the comparisons '
           'are exploratory. Deaths are shown as n (%). MS4A1 groups were defined by the cohort median.')
T1_HEAD = ['Characteristic', 'High MS4A1 (n = 241)', 'Low MS4A1 (n = 241)', 'P']
T1_ROWS = [
 ['Age, years', '66.2 \u00b1 9.7', '64.3 \u00b1 10.3', '0.051'],
 ['Sex, male, n (%)', '90 (37.3)', '129 (53.5)', '<0.001'],
 ['Pathological stage, n (%)', '', '', '<0.001'],
 ['  I', '150 (62.2)', '110 (45.6)', ''],
 ['  II', '52 (21.6)', '67 (27.8)', ''],
 ['  III', '33 (13.7)', '45 (18.7)', ''],
 ['  IV', '6 (2.5)', '19 (7.9)', ''],
 ['T category, n (%)*', '', '', '<0.001'],
 ['  T1', '95 (49.5)', '43 (23.6)', ''],
 ['  T2', '84 (43.8)', '103 (56.6)', ''],
 ['  T3\u2013T4', '13 (6.8)', '36 (19.8)', ''],
 ['N category, n (%)*', '', '', '0.009'],
 ['  N0', '138 (74.6)', '108 (60.3)', ''],
 ['  N1', '24 (13.0)', '44 (24.6)', ''],
 ['  N2\u2013N3', '23 (12.4)', '27 (15.1)', ''],
 ['Deaths, n (%)', '66 (27.4)', '111 (46.1)', '<0.001'],
]

T2_NOTE = ('Table 2. Univariable and multivariable Cox regression for overall survival in '
           'TCGA-LUAD. HR (95% CI), hazard ratio with 95% confidence interval; MS4A1 was scaled '
           'per 1 SD of its log2 TPM expression. Model 1 (sensitivity, largest complete-case set): '
           'age, sex, pathological stage; n = 482, 177 deaths. Model 2 (prespecified primary): '
           'age, sex, stage, T and N categories; n = 364, 118 deaths. Model 3 (exploratory '
           'sensitivity): Model 2 plus M category among patients with recorded M status; '
           'n = 263, 96 deaths. Stage, T, N and M were entered as ordinal categories. P values '
           'are nominal.')
T2_HEAD = ['Model', 'Variable', 'HR (95% CI)', 'P']
T2_ROWS = [
 ['Univariable', 'MS4A1, per SD', '0.70 (0.60\u20130.81)', '2.0 \u00d7 10\u207b\u2076'],
 ['Univariable', 'MS4A1, high vs low', '0.57 (0.42\u20130.77)', '3.1 \u00d7 10\u207b\u2074'],
 ['Model 1', 'MS4A1, per SD', '0.73 (0.63\u20130.85)', '5.1 \u00d7 10\u207b\u2075'],
 ['Model 1', 'Age, per 10 years', '1.15 (0.98\u20131.33)', '0.08'],
 ['Model 1', 'Sex, male', '0.92 (0.68\u20131.24)', '0.58'],
 ['Model 1', 'Stage, per category', '1.57 (1.36\u20131.81)', '7.2 \u00d7 10\u207b\u00b9\u2070'],
 ['Model 2', 'MS4A1, per SD', '0.74 (0.61\u20130.89)', '0.002'],
 ['Model 2', 'Age, per 10 years', '1.12 (0.93\u20131.36)', '0.23'],
 ['Model 2', 'Sex, male', '0.95 (0.65\u20131.37)', '0.77'],
 ['Model 2', 'Stage, per category', '1.44 (1.09\u20131.90)', '0.010'],
 ['Model 2', 'T category', '1.17 (0.93\u20131.48)', '0.17'],
 ['Model 2', 'N category', '1.06 (0.79\u20131.43)', '0.69'],
 ['Model 3', 'MS4A1, per SD', '0.69 (0.56\u20130.86)', '6.6 \u00d7 10\u207b\u2074'],
 ['Model 3', 'M category', '0.81 (0.26\u20132.51)', '0.71'],
]

T3_NOTE = ('Table 3. Association between MS4A1 expression (log2 TPM) and quanTIseq immune cell '
           'fractions in the TCGA-LUAD survival set (n = 482). \u03c1, Spearman correlation '
           'coefficient; P, nominal two-sided P value; BH q, Benjamini\u2013Hochberg adjusted P value '
           'across the 12 quanTIseq tests reported in this table (four statistics for three cell '
           'populations; the B-cell row is self-referential for partial analyses and is marked '
           '"\u2013"). "Partial \u03c1" is partial Spearman correlation controlling for the estimated '
           'B-cell fraction; "CLR partial \u03c1" is the same statistic computed on centered '
           'log-ratio transformed fractions. The CLR raw correlation for B cells is \u03c1 = 0.22 '
           '(P = 1.1 \u00d7 10\u207b\u2076, q = 3.3 \u00d7 10\u207b\u2076) and is reported in the text rather than '
           'in this table. Fractions are dimensionless relative estimates of the immune '
           'compartment. The corresponding CIBERSORT estimates and the complete q-value table are '
           'provided in Supplementary Table S1 and Code/outputs/Table3_qvalues.csv.')
T3_HEAD = ['Cell population', '\u03c1', 'P', 'BH q', 'Partial \u03c1', 'P', 'BH q',
           'CLR partial \u03c1', 'P', 'BH q']
T3_ROWS = [
 ['B cells', '0.64', '2.4 \u00d7 10\u207b\u2075\u2077', '1.4 \u00d7 10\u207b\u2075\u2076', '\u2013', '\u2013', '\u2013', '\u2013', '\u2013', '\u2013'],
 ['M1 macrophages', '0.32', '1.4 \u00d7 10\u207b\u00b9\u00b2', '5.8 \u00d7 10\u207b\u00b9\u00b2', '0.40', '<1 \u00d7 10\u207b\u00b9\u2075', '<1 \u00d7 10\u207b\u00b9\u2075', '0.08', '0.10', '0.17'],
 ['M2 macrophages', '0.04', '0.44', '0.59', '0.11', '0.013', '0.027', '\u22120.04', '0.43', '0.59'],
]

T4_NOTE = ('Table 4. Prognostic association of MS4A1 expression in the discovery and validation '
           'cohorts, expressed as hazard ratio per 1 SD of MS4A1 expression with 95% CI. For '
           'TCGA-LUAD and GSE68465, n and deaths are given for the univariable and the '
           'multivariable models, respectively, separated by "/". Pooled estimates come from '
           'inverse-variance fixed-effect meta-analysis of the three multivariable hazard ratios; '
           'a DerSimonian\u2013Laird random-effects model gave the same estimate (\u03c4\u00b2 = 0). '
           'Covariates: TCGA-LUAD, age, sex, stage, T and N; GSE31210, age, sex and stage; '
           'GSE68465, age, sex and pT category. Heterogeneity: Q = 1.16, I\u00b2 = 0% (no detectable '
           'heterogeneity); with three studies the test has low power. P values are nominal.')
T4_HEAD = ['Cohort (platform)', 'n', 'Deaths', 'Univariable HR (95% CI)', 'P',
           'Multivariable HR (95% CI)', 'P']
T4_ROWS = [
 ['TCGA-LUAD (RNA-seq)', '482/364', '177/118', '0.70 (0.60\u20130.81)', '2.0 \u00d7 10\u207b\u2076', '0.74 (0.61\u20130.89)', '0.002'],
 ['GSE31210 (GPL570)', '204', '30', '0.66 (0.38\u20131.16)', '0.15', '0.67 (0.40\u20131.12)', '0.13'],
 ['GSE68465 (GPL96)', '442/440', '236/235', '0.79 (0.66\u20130.95)', '0.012', '0.83 (0.70\u20131.00)', '0.045'],
 ['Pooled (fixed effect)', '\u2013', '\u2013', '\u2013', '\u2013', '0.78 (0.69\u20130.88)', '1.1 \u00d7 10\u207b\u2074'],
]

CAPTIONS = [
 ('Figure 1. Prognostic value of ESTIMATE-derived scores in LUAD (descriptive, pre-filter cohort). '
  'Kaplan\u2013Meier curves for overall survival in patients stratified at the median of each '
  'ESTIMATE score: (A) ImmuneScore, log-rank P = 0.014; (B) StromalScore, log-rank P = 0.016; '
  '(C) ESTIMATEScore, log-rank P = 0.010. Numbers at risk beneath each curve sum to 504 patients '
  'with survival annotation in the expression cohort used for ESTIMATE scoring. This figure was '
  'generated before the final survival analysis set (n = 482) was assembled and is retained as a '
  'descriptive illustration of the score-based stratification; it is not used for any prognostic '
  'estimate in this manuscript. P values are nominal and exploratory.'),
 ('Figure 2. Identification of manganese metabolism-related differentially expressed genes in '
  'the 500-tumor expression cohort. (A, B) Heatmaps of differentially expressed genes between '
  'high- and low-score groups defined by median ImmuneScore (1,307 genes: 727 up, 580 down) and '
  'StromalScore (1,078 genes: 604 up, 474 down). (C, D) Venn diagrams of commonly upregulated '
  '(250) and commonly downregulated (315) genes between the two score-based comparisons. '
  '(E) Intersection of shared differentially expressed genes with the 3,084 GeneCards manganese '
  'metabolism-related genes, giving 111 manganese metabolism-related differentially expressed '
  'genes (MRDEGs). Differential-expression parameters were not archived; see Materials and Methods.'),
 ('Figure 3. Exploratory screening of manganese metabolism-related core genes. (A) Protein\u2013'
  'protein interaction network of the 111 MRDEGs (STRING/Cytoscape). (B) LASSO coefficient '
  'profile and (C) binomial deviance cross-validation curve (glmnet, binomial family); the '
  'binary endpoint, \u03bb selection rule, CV folds and random seed were not archived. (D) Overlap '
  'of the 41 network-derived and 13 LASSO-derived candidates, giving CCR2, MS4A1 and SLC6A4. '
  '(E) Univariable Cox regression of the three candidates; CCR2 and MS4A1 met P < 0.05 and were '
  'designated candidate core genes, whereas SLC6A4 did not. P values are nominal; "pvalue 0.000" '
  'in the panel denotes P < 0.001. No training/validation split was applied to this pipeline.'),
 ('Figure 4. Descriptive enrichment output for the two candidate core genes (CCR2 and MS4A1). '
  '(A) Gene Ontology enrichment (biological process, cellular component, molecular function); '
  'color indicates nominal P value. (B) KEGG pathway enrichment; color indicates adjusted P '
  'value with a scale upper bound of 0.060, so some displayed terms exceed 0.05. Each term '
  'contains one or two input genes (Count = 1 for all four KEGG terms), and the results restate '
  'the annotation of the input list. The background gene set and adjustment method were not '
  'archived; the figure is not used for mechanistic inference.'),
 ('Figure 5. Expression and prognostic relevance of MS4A1 in LUAD (final analysis set). '
  '(A) MS4A1 expression in tumor (n = 500) and normal (n = 59) tissue, log2 TPM; boxplots show '
  'median and interquartile range, Mann\u2013Whitney U test, P = 7.4 \u00d7 10\u207b\u2077. (B) Kaplan\u2013Meier '
  'curves for overall survival by median MS4A1 expression (n = 482, 177 deaths; log-rank '
  'P = 2.6 \u00d7 10\u207b\u2074), with numbers at risk at 0, 5, 10, 15 and 20 years. (C\u2013F) MS4A1 '
  'expression by T category (C), N category (D), M category (E) and pathological stage (F); '
  'Kruskal\u2013Wallis P values are 5.5 \u00d7 10\u207b\u2079 (q = 2.2 \u00d7 10\u207b\u2078), 0.0033 '
  '(q = 0.0044), 0.096 (q = 0.096) and 3.0 \u00d7 10\u207b\u2074 (q = 6.0 \u00d7 10\u207b\u2074), '
  'Benjamini\u2013Hochberg corrected across the four tests. Group sizes are given beneath each box; '
  'y-axes are MS4A1 expression in log2 TPM. The multivariable hazard ratio is reported in Table 2.'),
 ('Figure 6. Association between MS4A1 expression and quanTIseq immune cell fractions '
  '(n = 482). (A\u2013D) Scatter plots with Spearman \u03c1, nominal P and Benjamini\u2013Hochberg q '
  '(four tests): (A) B cells, \u03c1 = 0.64, P = 2.4 \u00d7 10\u207b\u2075\u2077; (B) M1 macrophages, '
  '\u03c1 = 0.32, P = 1.4 \u00d7 10\u207b\u00b9\u00b2; (C) M2 macrophages, \u03c1 = 0.04, P = 0.44; (D) CD8 '
  'T cells, \u03c1 = 0.29, P = 6.0 \u00d7 10\u207b\u00b9\u00b9. q values were <1 \u00d7 10\u207b\u00b9\u2070 for A, B and '
  'D and 0.45 for C. Axes are MS4A1 expression (log2 TPM) and the estimated dimensionless '
  'immune cell fraction; the red line is a linear fit for display only. (E) Grouped boxplots of '
  'all ten quanTIseq fractions in low- and high-MS4A1 groups; Mann\u2013Whitney P with '
  'Benjamini\u2013Hochberg q across ten comparisons: B cells, M1 macrophages, monocytes, CD8 T '
  'cells and dendritic cells q < 0.01; neutrophils q = 0.0089; CD4 T cells q = 0.015; M2 '
  'macrophages q = 0.061; NK cells q = 0.44; Tregs q = 0.89. Fractions are deconvolution '
  'estimates, not measured cell abundances; B-cell-adjusted and CLR results are in Table 3.'),
 ('Figure 7. External validation of the prognostic association of MS4A1 in LUAD. (A) '
  'Kaplan\u2013Meier curves for overall survival in GSE31210 (n = 204, 30 deaths) by median MS4A1 '
  'expression; HR per SD 0.66 (0.38\u20131.16), log-rank P = 0.294. (B) Kaplan\u2013Meier curves in '
  'GSE68465 (n = 442, 236 deaths); HR per SD 0.79 (0.66\u20130.95), log-rank P = 0.075. Numbers at '
  'risk are given beneath both curves in days. (C) Forest plot of multivariable hazard ratios '
  'per 1 SD of MS4A1 expression in TCGA-LUAD (n = 364, 118 events; age, sex, stage, T, N), '
  'GSE31210 (n = 204, 30 events; age, sex, stage) and GSE68465 (n = 440, 235 events; age, sex, '
  'pT), with the fixed-effect pooled estimate 0.78 (0.69\u20130.88); the dotted vertical line '
  'indicates HR = 1.0 and the x-axis is on a logarithmic scale. HR, hazard ratio; CI, confidence '
  'interval; Q = 1.16, I\u00b2 = 0%.'),
]


def build():
    doc = Document()
    setup(doc)
    # ---- title page information
    P(doc, TITLE, size=15, bold=True, align='center', after=10, spacing=1.3)
    P(doc, 'Running title: ' + RUNNING, size=10, italic=True, align='center', after=10)
    P(doc, 'Fangduo Han\u00b9\u2020, Rangzhi Wu\u00b9,\u00b2\u2020, Qin Han\u00b3, Shuizhu Hu\u00b9, '
           'Jinhua Wang\u00b9, Jianhong Xiao\u00b9*, Chuanqi Zhu\u00b9*',
      size=11, align='center', after=4)
    P(doc, '\u00b9 Department of Respiratory Medicine, Mindong Hospital of Ningde City, Ningde, '
           'Fujian 355000, China', size=9.5, align='center', after=0)
    P(doc, '\u00b2 North Sichuan Medical College, Nanchong, Sichuan 637000, China',
      size=9.5, align='center', after=0)
    P(doc, '\u00b3 Department of Respiratory Medicine, Xiapu County Hospital, Ningde, '
           'Fujian 355100, China', size=9.5, align='center', after=6)
    P(doc, '\u2020 These authors contributed equally to this work and share first authorship.',
      size=9.5, align='center', after=6)
    P(doc, '* Correspondence: Chuanqi Zhu, zhuchuanqi@fjmu.edu.cn, '
           'ORCID 0000-0003-1104-5522; Jianhong Xiao, xjh1030@sina.com, '
           'ORCID 0009-0000-8633-2767.', size=9.5, align='center', after=8)

    # main-text word count (computed later and patched)
    main_words = sum(len(re.findall(r"\b[\w\u2019'\u2212-]+\b", t))
                     for t in INTRODUCTION + DISCUSSION)
    for _, ps in METHODS:
        main_words += sum(len(re.findall(r"\b[\w\u2019'\u2212-]+\b", t)) for t in ps)
    for _, ps in RESULTS:
        main_words += sum(len(re.findall(r"\b[\w\u2019'\u2212-]+\b", t)) for t in ps)
    P(doc, 'Article type: Original Research  |  Main text: %d words  |  '
           '7 figures  |  4 tables  |  1 supplementary table' % main_words,
      size=9.5, italic=True, align='center', after=12)

    # ---- abstract
    H(doc, 'Abstract')
    for lab, txt in ABSTRACT:
        rich(doc, [(lab + ': ', True, False), (txt, False, False)],
             size=10.5, spacing=1.35, after=5)
    wc = sum(len(re.findall(r"\b[\w\u2019'\u2212-]+\b", lab + ' ' + txt))
             for lab, txt in ABSTRACT)
    P(doc, 'Abstract word count: %d / 350' % wc, size=9, italic=True, after=8)
    P(doc, 'Keywords: lung adenocarcinoma; MS4A1; B-cell infiltration; tertiary lymphoid '
           'structures; tumor microenvironment; prognostic biomarker; external validation',
      size=10.5, after=12)

    # ---- body
    H(doc, 'Introduction')
    for t in INTRODUCTION:
        P(doc, t, align='justify')

    H(doc, 'Materials and Methods')
    for sub, ps in METHODS:
        H(doc, sub, 2)
        for t in ps:
            P(doc, t, align='justify')

    H(doc, 'Results')
    for sub, ps in RESULTS:
        H(doc, sub, 2)
        for t in ps:
            P(doc, t, align='justify')

    H(doc, 'Discussion')
    for t in DISCUSSION:
        P(doc, t, align='justify')

    # ---- end matter in Frontiers order
    H(doc, 'Data Availability Statement')
    P(doc, DATA_AVAIL, align='justify')
    H(doc, 'Ethics Statement')
    P(doc, ETHICS, align='justify')
    H(doc, 'Author Contributions')
    P(doc, AUTHOR_CONTRIB, align='justify')
    H(doc, 'Funding')
    P(doc, FUNDING, align='justify')
    H(doc, 'Acknowledgments')
    P(doc, ACKN, align='justify')
    H(doc, 'Conflict of Interest')
    P(doc, COI, align='justify')

    # ---- references
    H(doc, 'References')
    for i, r in enumerate(REFERENCES, 1):
        P(doc, '%d. %s' % (i, r), size=9.5, spacing=1.15, after=3)

    # ---- tables (end of manuscript, editable)
    doc.add_page_break()
    H(doc, 'Tables')
    for note, head, rows in [(T1_NOTE, T1_HEAD, T1_ROWS), (T2_NOTE, T2_HEAD, T2_ROWS),
                             (T3_NOTE, T3_HEAD, T3_ROWS), (T4_NOTE, T4_HEAD, T4_ROWS)]:
        P(doc, note, size=9, spacing=1.2, after=6)
        three_line_table(doc, head, rows, font=8 if len(head) >= 8 else 9)
        P(doc, '', size=6, after=8)

    # ---- figure captions
    doc.add_page_break()
    H(doc, 'Figure Captions')
    for c in CAPTIONS:
        P(doc, c, size=9.5, spacing=1.25, after=8)

    doc.save(OUT)
    print('saved', OUT)
    print('main text words:', main_words, '| abstract words:', wc,
          '| references:', len(REFERENCES))

    # ---- citation audit
    body = '\n'.join(INTRODUCTION + DISCUSSION +
                     [x for _, ps in METHODS + RESULTS for x in ps])
    cites = re.findall(r'\((\d+(?:\s*[\u2013,-]\s*\d+)*(?:,\s*\d+)*)\)', body)
    nums = set()
    for c in cites:
        for part in re.split(r'[,]', c):
            part = part.strip()
            if '\u2013' in part or '-' in part:
                a, b = re.split(r'[\u2013-]', part)
                nums.update(range(int(a), int(b) + 1))
            elif part.isdigit():
                nums.add(int(part))
    missing = sorted(set(range(1, len(REFERENCES) + 1)) - nums)
    extra = sorted(n for n in nums if n < 1 or n > len(REFERENCES))
    print('cited numbers:', len(nums), '| missing:', missing, '| out of range:', extra)
    return doc


if __name__ == '__main__':
    build()
