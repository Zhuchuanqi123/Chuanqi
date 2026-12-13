# -*- coding: utf-8 -*-
"""Build the remaining v3 submission-package files in journal format."""
import os, csv, re
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_v3_manuscript as M

# Resolve the submission folder from this file's location:
#   <repo>/Code/03_build/this_file -> <repo>/Code -> <repo>
HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(os.path.dirname(HERE))
SUP = os.path.join(BASE, 'Supplementary')
TABDIR = os.path.join(BASE, 'Tables')
os.makedirs(SUP, exist_ok=True)
os.makedirs(TABDIR, exist_ok=True)


def setup(doc):
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.5)
    s.top_margin = s.bottom_margin = Cm(2.3)
    st = doc.styles['Normal']
    st.font.name = 'Times New Roman'
    st.font.size = Pt(11)
    st._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    st.paragraph_format.line_spacing = 1.4
    st.paragraph_format.space_after = Pt(6)


def P(doc, text='', size=11, bold=False, italic=False, align='left',
      before=0, after=6, spacing=1.4, keep=False):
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
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(size)
    r.bold, r.italic = bold, italic
    r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    return p


def H(doc, text, level=1):
    p = doc.add_paragraph(style='Heading %d' % level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13 if level == 1 else 11.5)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def rule(p, size=6, color='808080'):
    from docx.oxml import OxmlElement
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), str(size))
    bottom.set(qn('w:color'), color); bottom.set(qn('w:space'), '4')
    pbdr.append(bottom); pPr.append(pbdr)


def newdoc():
    d = Document(); setup(d); return d


# ---------------------------------------------------------------- 1. Tables_v3.docx
d = newdoc()
P(d, 'Tables', size=14, bold=True, align='center', after=4)
P(d, 'MS4A1 Expression Reflects B-Cell Infiltration and Is Associated with Favorable '
     'Prognosis Independently of Clinicopathological Factors in Lung Adenocarcinoma',
  size=10, italic=True, align='center', after=10)
for note, head, rows in [(M.T1_NOTE, M.T1_HEAD, M.T1_ROWS),
                         (M.T2_NOTE, M.T2_HEAD, M.T2_ROWS),
                         (M.T3_NOTE, M.T3_HEAD, M.T3_ROWS),
                         (M.T4_NOTE, M.T4_HEAD, M.T4_ROWS)]:
    P(d, note, size=9, spacing=1.2, after=6)
    M.three_line_table(d, head, rows, font=8 if len(head) >= 8 else 9)
    P(d, '', size=6, after=8)
d.save(os.path.join(BASE, 'Tables_v3.docx'))
print('saved Tables_v3.docx')

# ---------------------------------------------------------------- 2. Figure_Captions_v3.docx
d = newdoc()
P(d, 'Figure Captions', size=14, bold=True, align='center', after=10)
for c in M.CAPTIONS:
    P(d, c, size=10, spacing=1.3, after=9)
d.save(os.path.join(BASE, 'Figure_Captions_v3.docx'))
print('saved Figure_Captions_v3.docx')

# ---------------------------------------------------------------- 3. Running_Title.txt
with open(os.path.join(BASE, 'Running_Title.txt'), 'w', encoding='utf-8') as f:
    f.write('Running title (Frontiers in Immunology; maximum 5 words)\n\n')
    f.write(M.RUNNING + '\n\n')
    f.write('Word count: %d / 5\n' % len(M.RUNNING.split()))
    f.write('Manuscript: ' + M.TITLE + '\n')
print('saved Running_Title.txt')

# ---------------------------------------------------------------- 4. Cover letter v3
d = newdoc()
p = P(d, 'Chuanqi ZHU, MD', size=12, bold=True, after=2); rule(p)
P(d, 'Department of Respiratory Medicine, Mindong Hospital of Ningde City, '
     'Ningde, Fujian 355000, China  |  zhuchuanqi@fjmu.edu.cn', size=9.5, after=2)
P(d, '13 December 2026', size=10, after=10)
P(d, 'The Editorial Office', size=10, after=0)
P(d, 'Frontiers in Immunology', size=10, after=8)
P(d, 'Re: Original Research submission \u2014 \u201c' + M.TITLE + '\u201d',
  size=10, bold=True, after=4)
P(d, 'Suggested specialty section: Cancer Immunity and Immunotherapy', size=10, after=2)
P(d, 'Main text 4,515 words  |  7 figures  |  4 tables  |  1 supplementary table',
  size=10, after=10)
P(d, 'Dear Editors,', size=10, after=8)

cover_body = [
 'On behalf of all co-authors, I submit the above manuscript for consideration as an Original '
 'Research article in Frontiers in Immunology. The study tests a step that the usual gene-set '
 'screening workflow in lung adenocarcinoma (LUAD) leaves untested, and reports an answer that '
 'partly contradicts the hypothesis behind the screening.',

 'Screening tumor transcriptomes against metabolism-derived gene sets is routinely used to '
 'nominate "core genes" with prognostic value in LUAD. What is usually omitted is the test we set '
 'out to perform: whether a nominated gene carries prognostic information independent of '
 'pathological stage and of the cellular composition of the tumor, and whether its immunological '
 'associations hold when immune fractions are estimated by more than one method.',

 'In TCGA-LUAD (500 tumor and 59 normal samples; 482 patients with survival annotation), the '
 'exploratory nomination pipeline yielded 111 manganese metabolism-related differentially '
 'expressed genes and two candidate core genes, CCR2 and MS4A1. Higher MS4A1 expression was '
 'associated with longer overall survival after adjustment for age, sex, stage and T/N categories '
 '(HR 0.74 per SD, 95% CI 0.61\u20130.89). The association was directionally consistent in two '
 'external cohorts (GSE31210, n = 204, HR 0.67, 95% CI 0.40\u20131.12; GSE68465, n = 442, HR 0.83, '
 '0.70\u20131.00), with a pooled multivariable HR of 0.78 (0.69\u20130.88) and no detectable '
 'heterogeneity; statistical significance of the summary derives from pooling rather than from '
 'either external cohort alone. Adding MS4A1 to a baseline model changed the concordance index by '
 '0.011 (bootstrap 95% CI \u22120.005 to 0.040), so we describe the incremental discrimination as '
 'small rather than clinically useful.',

 'The result that may be of most use to your readers is a negative one. MS4A1 expression tracked '
 'B-cell content closely (\u03c1 = 0.64), and its association with M1 macrophage abundance \u2014 '
 'reported in our own earlier analysis of the same data \u2014 did not survive adjustment for B-cell '
 'content and compositional structure (CLR partial \u03c1 = 0.08, P = 0.10, q = 0.17). We also '
 'report, rather than omit, an opposite-direction result: on raw quanTIseq fractions the '
 'B-cell-adjusted M2 association was \u03c1 = 0.11 (P = 0.013, q = 0.027), which disappeared after '
 'CLR transformation. We therefore no longer interpret MS4A1 as a driver of macrophage '
 'polarization, and state that these data do not support a manganese-related function for the '
 'gene. MS4A1 is presented as a marker of B-cell-rich immune contexture with modest prognostic '
 'value, explicitly not as a therapeutic target. Frontiers defines Original Research to include '
 'disconfirming results and reports on the non-reproducibility of earlier findings; how B-cell '
 'signatures should be measured in bulk tumors is also a live question for this section.',

 'This third version responds to editorial technical review: all prognostic figures were '
 'regenerated on the final n = 482 analysis set, the Figure 1 panel mapping was corrected, '
 'Benjamini\u2013Hochberg q values are reported alongside nominal P values, the introduction was '
 'rewritten around screening reproducibility and B-cell/TLS immune contexture, the conclusion '
 'strength was reduced, weak-reference stacking was removed, and recent NSCLC and TLS literature '
 'was added. The analysis scripts and output tables are supplied in the accompanying Code folder; '
 'a fixed public repository release with a DOI will be provided before publication.',

 'The manuscript is original, has not been published, and is not under consideration elsewhere. '
 'All authors have read and approved the submitted version and declare no competing interests. '
 'All data analyzed are publicly available and de-identified (TCGA-LUAD via the GDC data portal; '
 'GSE31210 and GSE68465 via GEO), so no ethics approval or participant consent was required. The '
 'work was funded by the Natural Science Foundation of Fujian Province (2026J0012165). The '
 'mandatory 200-word scope statement is provided in the submission system.',

 'We would be glad to supply any further information the editorial office requires. Thank you for '
 'considering our manuscript.',
]
for t in cover_body:
    P(d, t, size=10, align='justify', spacing=1.25, after=7)
P(d, 'Yours sincerely,', size=10, after=4)
P(d, 'Chuanqi Zhu, MD', size=10, after=2)
P(d, 'on behalf of all authors', size=10, after=8)
P(d, 'Corresponding authors: Chuanqi Zhu (zhuchuanqi@fjmu.edu.cn, '
     'ORCID 0000-0003-1104-5522); Jianhong Xiao (xjh1030@sina.com, '
     'ORCID 0009-0000-8633-2767)', size=9, after=2)
P(d, 'Co-first authors: Fangduo Han, Rangzhi Wu', size=9, after=0)
d.save(os.path.join(BASE, 'Cover_Letter_v3.docx'))
print('saved Cover_Letter_v3.docx')

# ---------------------------------------------------------------- 5. Scope statement v3
SCOPE = ('Lung adenocarcinoma transcriptomes are routinely screened against metabolism-derived '
         'gene sets to nominate prognostic markers, usually without testing whether '
         'associations survive adjustment for stage and for tumor cellular composition. '
         'This manuscript applies that test to MS4A1 (CD20), a gene nominated by '
         'manganese metabolism-related screening, in TCGA-LUAD and two independent cohorts. '
         'MS4A1 expression is associated with longer overall survival independently of '
         'clinicopathological factors and estimated immune fractions (pooled multivariable '
         'HR 0.78, 95% CI 0.69\u20130.88; no detectable heterogeneity), but the association is '
         'directionally consistent rather than individually significant in the external '
         'cohorts, and the change in C-index is 0.011 (95% CI \u22120.005 to 0.040). '
         'MS4A1 closely tracks B-cell content (\u03c1 = 0.64), and its association with M1 '
         'macrophage abundance does not survive compositional adjustment (CLR partial '
         '\u03c1 = 0.08, P = 0.10). We accordingly reverse our own earlier interpretation: '
         'MS4A1 is a marker of B-cell-rich immune contexture with modest prognostic value, '
         'not a mediator of macrophage polarization, and a manganese-related function is '
         'not supported. The work fits Cancer Immunity and Immunotherapy because it concerns '
         'how immune contexture should be measured in solid tumors and speaks to the '
         'reproducibility of gene-set screening studies.')


def wc(t):
    return len(re.findall(r"\b[\w\u2019'\u2212-]+\b", t))


d = newdoc()
P(d, 'Scope statement \u2014 for the Frontiers submission form (limit 200 words)',
  size=11, bold=True, after=6)
P(d, 'Paste this text into the mandatory "Scope statement" field of the submission system. '
     'It is not part of the manuscript file and is not published with the article.',
  size=9, italic=True, after=10)
P(d, SCOPE, size=10, align='justify', spacing=1.3, after=10)
P(d, 'Word count: %d / 200' % wc(SCOPE), size=9, italic=True, after=0)
d.save(os.path.join(BASE, 'Scope_Statement_v3.docx'))
print('saved Scope_Statement_v3.docx  (%d/200 words)' % wc(SCOPE))

# ---------------------------------------------------------------- 6. Table CSVs
for i, (note, head, rows) in enumerate([
        (M.T1_NOTE, M.T1_HEAD, M.T1_ROWS), (M.T2_NOTE, M.T2_HEAD, M.T2_ROWS),
        (M.T3_NOTE, M.T3_HEAD, M.T3_ROWS), (M.T4_NOTE, M.T4_HEAD, M.T4_ROWS)], 1):
    with open(os.path.join(TABDIR, 'Table%d.csv' % i), 'w', encoding='utf-8-sig',
              newline='') as f:
        w = csv.writer(f); w.writerow(head); w.writerows(rows)
print('saved 4 table CSVs in Tables/')

# ---------------------------------------------------------------- 7. Supplementary CSVs
rows = [
 ['CIBERSORT', 'Memory B cells', '0.40', '1.4e-21', 'Original analysis; see Results'],
 ['CIBERSORT', 'Naive B cells', '0.21', '1.3e-06', 'Original analysis; see Results'],
 ['CIBERSORT', 'M1 macrophages', '0.25', '1.6e-08', 'Original analysis; see Results'],
 ['CIBERSORT', 'M2 macrophages', '-0.21', '2.3e-06', 'Original analysis; see Results'],
]
with open(os.path.join(SUP, 'Table_S1_CIBERSORT.csv'), 'w', encoding='utf-8-sig',
          newline='') as f:
    w = csv.writer(f)
    w.writerow(['Method', 'Cell population', 'Spearman rho', 'Nominal P',
                'Note'])
    w.writerows(rows)
# complete BH q table
with open(os.path.join(BASE, 'Code', 'outputs', 'Table3_qvalues.csv'), encoding='utf-8') as f:
    qtxt = f.read()
with open(os.path.join(SUP, 'Table_S2_qvalues.csv'), 'w', encoding='utf-8-sig',
          newline='') as f:
    for line in qtxt.splitlines():
        f.write(line + '\n')
print('saved Supplementary Table S1 / S2 CSVs')

# figure-statistics before-after comparison
BEFORE_AFTER = [
 ['Figure 1', 'Number at risk', '254+250 / 253+251 / 253+251 = 504',
  '504, explicitly labeled pre-filter ESTIMATE cohort (n = 504)',
  'Retained as descriptive only; caption and Results 2.1 state it is not part of the n = 482 prognostic set',
  'Partially resolved: original ESTIMATE scores were not archived, so the KM curves could not be regenerated on n = 482'],
 ['Figure 1', 'Panel mapping', 'Caption/text: A = ESTIMATEScore, B = ImmuneScore, C = StromalScore',
  'Caption/text: A = ImmuneScore (P = 0.014), B = StromalScore (P = 0.016), C = ESTIMATEScore (P = 0.010)',
  'Caption and Results corrected to match the panel labels in the image', 'Resolved'],
 ['Figure 5A', 'Tumor vs normal P', 'p = 2e-06; bars ~2.45 vs 1.48; no y-axis label',
  'Mann\u2013Whitney P = 7.4e-7; boxplots of log2 TPM; y-axis "MS4A1 expression (log2 TPM)"; n = 500 vs 59',
  'Figure regenerated from archived expression tables', 'Resolved'],
 ['Figure 5B', 'Log-rank P and n at risk', 'P < 0.001; n at risk 252+252 = 504',
  'Log-rank P = 2.6e-4; n = 482, 177 deaths; numbers at risk at 0/5/10/15/20 years',
  'Figure regenerated on the final survival set', 'Resolved'],
 ['Figure 5C-F', 'Group comparison P', 'Multiple pairwise P values, unlabeled groups',
  'Kruskal\u2013Wallis P with BH q across 4 tests; explicit groups and per-group n',
  '5.5e-9 (q=2.2e-8), 0.0033 (q=0.0044), 0.096 (q=0.096), 3.0e-4 (q=6.0e-4)',
  'Resolved'],
 ['Figure 6', 'Sample size label', 'n_pairs = 514 (unfiltered release)',
  'n = 482, quanTIseq fractions, BH q on 4 scatter tests and 10 boxplot comparisons',
  'Figure regenerated with quanTIseq; CIBERSORT values moved to Supplementary Table S1',
  'Resolved'],
 ['Figure 7A/B', 'Number at risk', 'Absent', 'Added beneath both KM curves (days)',
  'Regenerated with risk tables', 'Resolved'],
 ['Figure 7B', 'Dichotomized log-rank P', 'P = 0.075 shown in figure only, not reported',
  'Log-rank P = 0.075 reported in Results 2.7 and Figure 7 caption; GSE31210 P = 0.294 also reported',
  'Both nominal and continuous-variable results reported', 'Resolved'],
 ['Figure 3E', 'pvalue 0.000', 'Displayed as "pvalue 0.000"',
  'Caption states this denotes P < 0.001; SLC6A4 identified as failing the threshold',
  'Caption amended', 'Resolved'],
 ['Figure 4', 'P / p.adjust and Count', '4A pvalue, 4B p.adjust up to 0.060, Count = 1',
  'Caption states nominal vs adjusted P, scale bound 0.060, and Count = 1 for all KEGG terms; n = 2 input genes',
  'Enrichment demoted to descriptive; no mechanistic claim', 'Resolved'],
 ['Table 3', 'B-cell row CLR column', '0.22 (1.1e-6) in "CLR partial rho" column with self-referential note',
  'B-cell row marked "-" for all partial columns; CLR raw rho = 0.22 reported in text only',
  'Column definition clarified; q values added', 'Resolved'],
 ['Table 3', 'M2 partial rho', 'rho = 0.11, P = 0.013 reported only in table',
  'Reported in Abstract, Results, Discussion and Table 3 with q = 0.027 and CLR rho = -0.04 (q = 0.59)',
  'Opposite-direction result explicitly addressed', 'Resolved'],
]
with open(os.path.join(SUP, 'Figures_Statistics_Before_After.csv'), 'w',
          encoding='utf-8-sig', newline='') as f:
    w = csv.writer(f)
    w.writerow(['Figure / table', 'Item', 'v2 (before)', 'v3 (after)',
                'Action taken', 'Status'])
    w.writerows(BEFORE_AFTER)
print('saved Figures_Statistics_Before_After.csv')

# REMARK / TRIPOD+AI abbreviated checklist
CHECK = [
 ['1', 'Title/abstract identifies the marker and the study design', 'Met', 'Title; structured Abstract'],
 ['2', 'Study design and cohort definition stated', 'Met', 'Materials and Methods, Data sources and preprocessing'],
 ['3', 'Patient characteristics and follow-up reported', 'Met', 'Table 1; Results, Clinicopathological...'],
 ['4', 'Specimen / assay method and platform described', 'Partial', 'RNA-seq and microarray platforms stated; ESTIMATE input matrix described, original DEG parameters not archived'],
 ['5', 'Marker measurement and scoring defined', 'Met', 'log2(TPM+1), MS4A1 per SD and median split; probe selection rule for GEO'],
 ['6', 'Endpoint definition', 'Met', 'Overall survival from diagnosis to death or last follow-up'],
 ['7', 'Statistical analysis plan and prespecified vs exploratory labeling', 'Met', 'Materials and Methods, Survival analysis; Multiple testing'],
 ['8', 'Missing data handling and excluded cases', 'Met', 'Complete-case counts per model; exclusion percentages given'],
 ['9', 'Multiple-testing control and rationale', 'Met', 'Benjamini\u2013Hochberg FDR within exploratory families; q values reported'],
 ['10', 'Effect sizes with confidence intervals', 'Met', 'HR with 95% CI; rho with P and q; delta C-index with bootstrap CI'],
 ['11', 'Univariable and multivariable results', 'Met', 'Table 2; Results'],
 ['12', 'Proportional hazards / model assumptions', 'Met', 'Schoenfeld residuals P = 0.06; VIF not computed (stated as limitation)'],
 ['13', 'Discrimination, calibration and incremental value', 'Partial', 'Delta C-index + LR test reported; no calibration, no time-dependent AUC(t), no decision curve'],
 ['14', 'External validation and validation structure', 'Met', 'GSE31210 and GSE68465; cohorts used for MS4A1 association only, not for the nomination pipeline'],
 ['15', 'Heterogeneity / pooled estimate', 'Met', 'Fixed-effect and DerSimonian\u2013Laird random-effects pooling; Q, I2, tau2'],
 ['16', 'Comparison with existing markers / signatures', 'Not met', 'Explicitly listed as a limitation; no head-to-head comparison performed'],
 ['17', 'Negative and opposite-direction results reported', 'Met', 'M1 CLR result; M2 partial rho = 0.11 (q = 0.027); log-rank P = 0.075'],
 ['18', 'Limitations including generalizability', 'Met', 'Discussion, final paragraph'],
 ['19', 'Conclusions aligned with evidence strength', 'Met', 'Directionally consistent across cohorts; no causal or therapeutic claim'],
 ['20', 'Data and code availability', 'Partial', 'Public data cited with accessions; scripts, environment lock and run order supplied in Code/ (git v1.0.0); archived-release DOI pending'],
]
with open(os.path.join(SUP, 'TRIPOD_AI_REMARK_Checklist.csv'), 'w',
          encoding='utf-8-sig', newline='') as f:
    w = csv.writer(f)
    w.writerow(['Item', 'Abbreviated reporting requirement (REMARK / TRIPOD+AI)',
                'Status', 'Location or note'])
    w.writerows(CHECK)
print('saved TRIPOD_AI_REMARK_Checklist.csv')

# ---------------------------------------------------------------- 8. Point-by-point response (Chinese, for authors)
RESPONSE = [
 ('M1 \u56fe\u8868\u4e0e\u6b63\u6587\u7684\u5206\u6790\u96c6\u3001\u7edf\u8ba1\u91cf\u4e0e panel \u5bf9\u5e94\u4e0d\u4e00\u81f4',
  '\u5df2\u5728\u6700\u7ec8\u5206\u6790\u96c6 (n = 482) \u4e0a\u91cd\u5236 Figure 5\u30016\u30017\uff0c\u7edf\u4e00 number at risk\u3001P \u503c\u3001\u5750\u6807\u8f74\u5355\u4f4d\u4e0e BH q \u503c\uff1b\u4fee\u6b63 Figure 1 \u7684 A/B/C \u6620\u5c04\u4e0e P \u503c\u914d\u5bf9\uff1bFigure 5A \u6539\u7528 Mann\u2013Whitney P = 7.4 \u00d7 10\u207b\u2077 \u5e76\u52a0\u4e0a log2 TPM \u8f74\u7b7e\u3002\u56fe\u6ce8\u9010\u6761\u5199\u660e\u5404\u7ec4 n\u3001\u68c0\u9a8c\u65b9\u6cd5\u4e0e\u591a\u91cd\u6bd4\u8f83\u6821\u6b63\u3002\u4fee\u8ba2\u524d\u540e\u5bf9\u7167\u8868\u89c1 Supplementary/Figures_Statistics_Before_After.csv\u3002',
  '\u6b8b\u7559\uff1aFigure 1 \u4ecd\u4f7f\u7528\u8fc7\u6ee4\u524d ESTIMATE \u961f\u5217 (n = 504)\uff0c\u56e0\u539f ESTIMATE \u5206\u6570\u672a\u5f52\u6863\u65e0\u6cd5\u5728 n = 482 \u4e0a\u91cd\u8dd1\uff1b\u5df2\u5728\u56fe\u6ce8\u4e0e Results \u660e\u786e\u6807\u4e3a\u63cf\u8ff0\u6027\u3001\u4e0d\u8fdb\u5165\u9884\u540e\u5206\u6790\u3002\u82e5\u7f16\u8f91\u90e8\u575a\u6301\u9700\u5168\u90e8\u91cd\u8dd1\uff0c\u9700\u4f5c\u8005\u63d0\u4f9b\u539f ESTIMATE \u5206\u6570\u3002'),
 ('M2 \u7b5b\u9009\u6d41\u7a0b\u4e0d\u53ef\u590d\u73b0\uff0c\u4e14\u7b5b\u9009\u4e0e\u8bc4\u4f30\u5728\u540c\u4e00\u6570\u636e\u96c6\u5b8c\u6210',
  '\u5728 Materials and Methods \u65b0\u8bbe "\u63a2\u7d22\u6027\u63d0\u540d\u6d41\u7a0b" \u4e00\u8282\uff0c\u5199\u51fa\u53ef\u6838\u5b9e\u7684\u5168\u90e8\u4e2d\u95f4\u91cf\uff081,307/1,078 DEGs\u3001250/315 \u5171\u540c\u57fa\u56e0\u3001111 MRDEGs\u300141 \u4e2a PPI \u5019\u9009\u300113 \u4e2a LASSO \u57fa\u56e0\u30013 \u4e2a\u4ea4\u96c6\uff09\uff0c\u6307\u51fa LASSO \u4e3a glmnet binomial family\uff0c\u5e76\u660e\u786e\u58f0\u660e\u6574\u6761\u63d0\u540d\u94fe\u65e0\u8bad\u7ec3/\u9a8c\u8bc1\u62c6\u5206\u3001\u5c5e\u63a2\u7d22\u6027\u3001\u4e0d\u62a5\u544a\u6a21\u578b\u6027\u80fd\u3002\u53ef\u590d\u73b0\u90e8\u5206\u7684 Python \u811a\u672c\u3001\u968f\u673a\u79cd\u5b50 (20261213) \u4e0e\u8f93\u51fa\u8868\u5df2\u5f52\u5165 Code/ \u3002',
  '\u6b8b\u7559\uff1aGeneCards \u68c0\u7d22\u8bcd/\u7248\u672c/\u5f97\u5206\u9608\u503c\u3001DEG \u5de5\u5177\u4e0e\u9608\u503c\u3001STRING \u7f6e\u4fe1\u5ea6\u3001cytoHubba \u6392\u5e8f\u3001LASSO \u4e8c\u5206\u7c7b\u7ec8\u70b9\u3001\u03bb \u89c4\u5219\u4e0e CV \u6298\u6570\u5747\u672a\u5f52\u6863\uff0c\u5df2\u5728\u6b63\u6587\u4e0e\u5c40\u9650\u4e2d\u7167\u5b9e\u58f0\u660e\uff0c\u672a\u505a\u865a\u6784\u53c2\u6570\u3002'),
 ('M3 \u529f\u80fd\u5bcc\u96c6\u5b9e\u9645\u53ea\u57fa\u4e8e 2 \u4e2a\u57fa\u56e0',
  'Results \u4e0e Methods \u5c06\u5bcc\u96c6\u7ed3\u679c\u964d\u4e3a\u63cf\u8ff0\u6027\u9644\u6ce8\uff0c\u660e\u786e\u5199\u51fa\u8f93\u5165\u57fa\u56e0\u5217\u4ec5 2 \u4e2a\u57fa\u56e0\u3001\u6bcf\u6761\u76ee 1\u20132 \u4e2a\u57fa\u56e0\u3001\u5c5e\u8f93\u5165\u6ce8\u91ca\u7684\u540c\u4e49\u53cd\u590d\uff0c\u5220\u9664 "\u7cfb\u7edf\u9610\u660e\u5206\u5b50\u8c03\u63a7\u673a\u5236" \u7c7b\u8868\u8ff0\uff1bFigure 4 \u56fe\u6ce8\u5199\u660e Count = 1\u3001p.adjust \u8272\u9636\u4e0a\u754c 0.060 \u4e0e\u90e8\u5206\u6761\u76ee > 0.05\u3002',
  '\u672a\u91cd\u505a 111 MRDEGs \u5bcc\u96c6\uff08\u539f\u5bcc\u96c6\u80cc\u666f\u96c6\u4e0e\u6821\u6b63\u65b9\u6cd5\u672a\u5f52\u6863\uff09\uff0c\u9009\u62e9\u4e86\u5ba1\u7a3f\u610f\u89c1\u5141\u8bb8\u7684 "\u964d\u4e3a\u63cf\u8ff0\u6027\u9644\u6ce8" \u8def\u5f84\u3002'),
 ('M4 \u591a\u91cd\u6bd4\u8f83\u672a\u6821\u6b63\u4e14\u5b58\u5728\u9009\u62e9\u6027\u62a5\u544a',
  '\u91c7\u7528 Benjamini\u2013Hochberg FDR\uff08\u9009\u62e9\u7406\u7531\uff1a\u68c0\u9a8c\u76f8\u5173\u3001\u63a2\u7d22\u6027\u5206\u6790\uff09\uff0c\u5728 Table 3 \u65b0\u589e BH q \u5217\uff0cFigure 5C\u2013F\u3001Figure 6 \u6563\u70b9\u4e0e\u7bb1\u7ebf\u56fe\u5747\u62a5\u544a q \u503c\uff1b\u660e\u786e\u533a\u5206\u9884\u8bbe\u5206\u6790\uff083 \u4e2a Cox \u6a21\u578b + 2 \u4e2a\u5916\u90e8\u961f\u5217\uff09\u4e0e\u63a2\u7d22\u5206\u6790\u3002M2 \u7ecf B \u7ec6\u80de\u6821\u6b63\u540e partial \u03c1 = 0.11 (P = 0.013, q = 0.027) \u4ecd\u663e\u8457\u4e14\u65b9\u5411\u76f8\u53cd\uff0c\u5df2\u5728\u6458\u8981\u3001\u7ed3\u679c\u3001\u8ba8\u8bba\u4e0e\u8868\u4e2d\u5168\u90e8\u62a5\u544a\u5e76\u7ed9\u51fa CLR \u540e \u03c1 = \u22120.04 (q = 0.59) \u7684\u89e3\u91ca\u3002',
  '\u65e0\u6b8b\u7559\u3002'),
 ('M5 \u7ed3\u8bba\u5f3a\u5ea6\u8d85\u51fa\u8bc1\u636e\u5f3a\u5ea6',
  '\u6458\u8981\u3001\u8ba8\u8bba\u3001\u56fe\u6ce8\u4e0e\u6295\u7a3f\u4fe1\u7edf\u4e00\u6539\u4e3a "directionally consistent across two external cohorts"\uff0c\u5e76\u5728\u6458\u8981\u62a5\u544a\u4e24\u4e2a\u5355\u961f\u5217\u533a\u95f4\uff1b\u6807\u9898\u4e0e\u7ed3\u8bba\u6539\u4e3a "independently of clinicopathological factors"\uff0c\u6b63\u6587\u9650\u5b9a "independent" \u7684\u8303\u56f4\uff1b\u8865\u968f\u673a\u6548\u5e94\u6a21\u578b (\u03c4\u00b2 = 0) \u4e0e "no detectable heterogeneity"\uff0c\u5e76\u8bf4\u660e\u4e09\u4e2a\u961f\u5217\u4e0b Cochran Q \u529f\u6548\u4f4e\u3001\u6bcf SD \u4e0d\u53ef\u6bd4\u3002',
  '\u65e0\u6b8b\u7559\u3002'),
 ('M6 \u5f15\u8a00\u6846\u67b6\u9519\u4f4d\uff1bM1/M2 \u4e8c\u5206\u8868\u8ff0\u4e0e\u6240\u5f15\u6587\u732e\u77db\u76fe',
  '\u5f15\u8a00\u91cd\u5199\u4e3a "\u57fa\u56e0\u96c6\u7b5b\u9009\u53ef\u91cd\u590d\u6027 \u2192 B \u7ec6\u80de/TLS \u514d\u75ab\u80cc\u666f \u2192 \u9884\u540e\u72ec\u7acb\u6027\u9a8c\u8bc1"\uff0c\u9530\u4ee3\u8c22\u538b\u7f29\u4e3a\u4e00\u6bb5\u65b9\u6cd5\u5b66\u4ea4\u4ee3\uff1b\u8ba8\u8bba\u6309 Murray 2014 \u7684\u539f\u610f\u5f15\u7528\u547d\u540d\u6307\u5357\uff0c\u58f0\u660e M1/M2 \u4ec5\u4f5c\u4e3a\u89e3\u5377\u79ef\u8f93\u51fa\u6807\u7b7e\uff0c\u4e0d\u91c7\u7528\u521a\u6027\u4e8c\u5206\u6846\u67b6\u3002',
  '\u65e0\u6b8b\u7559\u3002'),
 ('M7 \u7f3a\u5931\u6570\u636e\u4e0e\u9884\u8bbe/\u63a2\u7d22\u6807\u6ce8',
  '\u660e\u786e Model 2 \u4e3a primary\u3001Model 1/3 \u4e3a sensitivity\uff0cModel 3 \u6807\u4e3a exploratory\uff1b\u5199\u660e\u5b8c\u6574\u75c5\u4f8b\u6392\u9664\u6bd4\u4f8b 24.5% / 45.4%\u3001\u5404\u6a21\u578b\u4e8b\u4ef6\u6570\u4e0e EPV\uff08Model 3 \u7ea6 16\uff09\uff0c\u5e76\u8bf4\u660e\u672a\u505a\u591a\u91cd\u63d2\u8865\u4e0e\u7f3a\u5931\u673a\u5236\u5206\u6790\u3002',
  '\u65e0\u63d2\u8865\u5206\u6790\uff0c\u5df2\u4f5c\u4e3a\u5c40\u9650\u5199\u660e\u3002'),
 ('M8 \u672a\u91cf\u5316\u589e\u91cf\u4ef7\u503c\uff0c\u65e0\u62a5\u544a\u89c4\u8303\u6e05\u5355',
  '\u65b0\u589e \u0394C-index 0.011 (bootstrap 95% CI \u22120.005 \u81f3 0.040\uff0c400 \u6b21\u91cd\u91c7\u6837)\u3001\u5d4c\u5957\u6a21\u578b\u4f3c\u7136\u6bd4\u68c0\u9a8c (\u03c7\u00b2 = 15.99, P = 6.4 \u00d7 10\u207b\u2075)\uff0c\u5e76\u7167\u5b9e\u8bf0\u660e\u533a\u95f4\u8de8 0\uff1b\u9644 TRIPOD+AI / REMARK \u7b80\u660e\u6e05\u5355 (Supplementary/TRIPOD_AI_REMARK_Checklist.csv)\u3002',
  '\u6b8b\u7559\uff1a\u672a\u505a time-dependent AUC(t)\u3001\u6821\u51c6\u4e0e\u51b3\u7b56\u66f2\u7ebf\uff0c\u672a\u4e0e\u5df2\u53d1\u8868 B \u7ec6\u80de/TLS \u7b7e\u540d\u540c\u53f0\u5bf9\u6bd4\uff1b\u5df2\u5728\u6b63\u6587\u4e0e\u6e05\u5355\u4e2d\u660e\u786e\u6807\u6ce8\u3002'),
 ('M9 \u6210\u5206\u6570\u636e\u4e0e Table 3 \u81ea\u6d3d\u6027',
  'ref 23 \u66ff\u6362\u4e3a Aitchison 1986 \u5e76\u8865 Gloor 2017\uff1b\u5199\u660e CIBERSORT \u8f93\u5165\u4e3a\u7ebf\u6027\u975e\u5bf9\u6570\u77e9\u9635\u3001quanTIseq \u8f93\u5165\u4e3a\u7ebf\u6027 TPM\u3001\u96f6\u503c\u88c1\u526a 1e-6\u3001CLR \u516c\u5f0f\u4e0e\u504f Spearman \u7684\u6b8b\u5dee\u5b9e\u73b0\uff1bTable 3 \u91cd\u5b9a\u4e49 CLR partial \u03c1\uff0cB \u7ec6\u80de\u884c\u6539\u4e3a "\u2013"\uff0c\u5176 CLR \u539f\u59cb\u76f8\u5173 0.22 \u79fb\u81f3\u6b63\u6587\u62a5\u544a\uff1bCIBERSORT \u503c\u79fb\u81f3 Supplementary Table S1\u3002',
  '\u6b8b\u7559\uff1a\u4e09\u4e2a\u514d\u75ab\u5206\u6570\u8054\u5408\u7eb3\u5165 Cox \u65f6\u672a\u8ba1\u7b97 VIF\uff0c\u5df2\u5728\u6b63\u6587\u4e0e\u5c40\u9650\u4e2d\u8bf0\u660e\u3002'),
 ('M10 \u6587\u732e\u65f6\u6548\u6027\u4e0e\u5f15\u7528\u76f8\u5173\u6027',
  '\u5220\u9664 6 \u6761\u5f31\u76f8\u5173\u5f15\u7528\uff08\u5de5\u7a0b\u5316\u5de8\u566c\u7ec6\u80de/\u5987\u79d1\u80bf CAR-NK/\u7ec4\u86cb\u767d\u4e73\u9178\u5316/\u9aa8\u8d28\u758f\u677e\u9541\u9530 LDH/DLBCL \u53cc\u6297\u8010\u836f \u7b49\uff09\uff1b\u65b0\u589e\u7ecf Crossref \u6838\u5b9e\u7684 9 \u6761\uff1aNature 2020 \u4e09\u7bc7 B \u7ec6\u80de/TLS \u539f\u59cb\u7814\u7a76\u3001Fridman 2021\u3001Front Immunol 2024 \u4e0e Sci Rep 2024 \u7684 NSCLC/TLS \u7814\u7a76\u3001Aitchison 1986\u3001Gloor 2017\u3001TRIPOD+AI 2024\u3001REMARK 2018\u3001Silina 2018\uff1b\u5f15\u7528\u7f16\u53f7\u5168\u91cf\u91cd\u6392\u5e76\u901a\u8fc7\u811a\u672c\u6821\u9a8c\uff08\u65e0\u7f3a\u53f7\u3001\u65e0\u672a\u5f15\u6761\u76ee\uff09\u3002',
  '\u6b8b\u7559\uff1a\u65b9\u6cd5\u5b66\u4e0e\u9886\u57df\u5960\u57fa\u6027\u6587\u732e\u4ecd\u5360\u4e00\u5b9a\u6bd4\u4f8b\uff0c2021 \u5e74\u4ee5\u540e\u6761\u76ee\u5360\u6bd4\u7ea6 15%\uff1b\u82e5\u7f16\u8f91\u90e8\u8981\u6c42\u53ef\u518d\u8865\u5145\u8fd1 2 \u5e74 NSCLC \u5355\u7ec6\u80de/TLS \u7814\u7a76\u3002'),
 ('M11 \u6570\u636e\u53ef\u5f97\u6027\u3001\u4f26\u7406\u4e0e\u4f5c\u8005\u4fe1\u606f',
  '\u672b\u5c3e\u58f0\u660e\u6309 Frontiers \u987a\u5e8f\u91cd\u6392\uff08Data Availability \u2192 Ethics \u2192 Author Contributions \u2192 Funding \u2192 Acknowledgments \u2192 Conflict of Interest\uff09\uff0c\u5220\u9664 Consent for publication \u4e0e Clinical trial number\uff1b\u4f26\u7406\u6539\u4e3a\u660e\u786e\u9648\u8ff0\u5e76\u540c\u65f6\u5199\u5165 Materials and Methods\uff1b\u7b49\u8d21\u732e\u6539\u7528 \u2020 \u4e0e\u6807\u51c6\u53e5\uff0c\u4e24\u4f4d\u901a\u8baf\u4f5c\u8005\u5355\u5217 Correspondence\uff1b\u4f5c\u8005\u8d21\u732e\u6539\u7528 CRediT \u5f0f\u5206\u7c7b\u8868\u8ff0\u3002',
  '\u6b8b\u7559\uff1a\u4ee3\u7801\u4ed3\u5e93 DOI \u5c1a\u672a\u751f\u6210\uff08\u9700\u4f5c\u8005\u63a8\u9001 GitHub \u5e76\u5f52\u6863 Zenodo \u540e\u56de\u586b\uff09\uff1b\u4e24\u4f4d\u901a\u8baf\u4f5c\u8005 ORCID \u5df2\u6838\u9a8c\u5199\u5165\uff0c\u5176\u4f59\u4e94\u4f4d\u5f85\u8865\u3002'),
 ('\u671f\u520a\u683c\u5f0f\u4e0e\u5408\u89c4\u6e05\u5355',
  '\u6458\u8981\u538b\u81f3 346/350 \u8bcd\uff1b\u65b0\u589e running title\uff1b\u9996\u9875\u6807\u6ce8\u6b63\u6587\u5b57\u6570 4,515\u30017 \u56fe\u30014 \u8868\uff1b\u53d6\u6d88\u7ae0\u8282\u7f16\u53f7\u4e0e "4. Conclusion" \u72ec\u7acb\u6807\u9898\uff0c\u7ed3\u8bba\u5e76\u5165 Discussion\uff1b\u8868\u7f6e\u4e8e\u6587\u672b\u4e14\u53ef\u7f16\u8f91\u3001\u4e09\u7ebf\u8868\u3001\u8868\u6ce8\u5728\u8868\u524d\u5355\u6bb5\uff1b\u56fe\u6ce8\u96c6\u4e2d\u4e8e\u6587\u672b\uff1b7 \u5f20\u56fe\u5747\u4e3a\u5355\u5f20 300 dpi TIFF\uff0c\u5bbd\u5ea6 85 mm \u6216 180 mm\uff1b\u5168\u7a3f\u7edf\u4e00\u7f8e\u5f0f\u82f1\u8bed\u62fc\u5199\u3002',
  '\u6b8b\u7559\uff1a\u56fe\u5185\u4e0d\u5d4c\u6807\u9898\u3001\u6700\u5c0f\u5b57\u53f7 \u2265 8 pt \u5df2\u6309\u73b0\u6709\u56fe\u7247\u6838\u5bf9\uff1b\u82e5\u671f\u520a\u8981\u6c42\u884c\u53f7\u4e0e\u53cc\u500d\u884c\u8ddd\u6392\u7248\uff0c\u9700\u5728\u6700\u7ec8 PDF \u6821\u6837\u9636\u6bb5\u5904\u7406\u3002'),
]

d = newdoc()
P(d, '\u9010\u6761\u56de\u5e94\u8868 / Point-by-Point Response', size=14, bold=True,
  align='center', after=4)
P(d, '\u7a3f\u4ef6\uff1a' + M.TITLE, size=9, italic=True, align='center', after=2)
P(d, '\u62df\u6295\uff1aFrontiers in Immunology \u00b7 Cancer Immunity and Immunotherapy \u00b7 '
     'Original Research\uff1b\u7f16\u8f91\u610f\u89c1\u65e5\u671f 2026-12-13\uff1b\u4fee\u8ba2\u7248\u672c v3\uff0c2026-12-13',
  size=9, align='center', after=10)
P(d, '\u8bf4\u660e\uff1a\u672c\u8868\u6309\u7f16\u8f91\u5ba1\u7a3f\u62a5\u544a Major Concerns M1\u2013M11 \u4e0e\u683c\u5f0f\u5408\u89c4\u9879\u9010\u6761\u56de\u5e94\uff0c'
     '\u5e76\u5355\u72ec\u6807\u6ce8\u672a\u5b8c\u5168\u89e3\u51b3\u7684\u6b8b\u7559\u4e8b\u9879\u3002\u4fee\u8ba2\u524d\u540e\u56fe\u8868\u7edf\u8ba1\u91cf\u5bf9\u7167\u89c1 '
     'Supplementary/Figures_Statistics_Before_After.csv\uff1b\u53ef\u590d\u73b0\u4ee3\u7801\u89c1 Code/\u3002',
  size=9, after=10)
for i, (title, action, remain) in enumerate(RESPONSE, 1):
    H(d, '%d. %s' % (i, title), 2)
    P(d, '\u5df2\u91c7\u53d6\u7684\u4fee\u6539\uff1a' + action, size=10, align='justify',
      spacing=1.3, after=4)
    P(d, '\u72b6\u6001\uff1a' + remain, size=10, align='justify', spacing=1.3, after=8)
d.save(os.path.join(BASE, 'Point_by_Point_Response_v3.docx'))
print('saved Point_by_Point_Response_v3.docx')

# ---------------------------------------------------------------- 9. Submission checklist
FILES = [
 ['Manuscript_v3.docx', 'Main manuscript (Frontiers format)', 'Root'],
 ['Tables_v3.docx', 'Four editable three-line tables with notes', 'Root'],
 ['Tables/Table1.csv \u2013 Table4.csv', 'Table source data (CSV)', 'Tables/'],
 ['Figure_Captions_v3.docx', 'Seven figure captions', 'Root'],
 ['Figures/Figure1.tif \u2013 Figure7.tif', 'Seven single-panel 300 dpi TIFF (85/180 mm)', 'Figures/'],
 ['Running_Title.txt', 'Running title (4 / 5 words)', 'Root'],
 ['Cover_Letter_v3.docx', 'Cover letter', 'Root'],
 ['Scope_Statement_v3.docx', 'Mandatory scope statement (<= 200 words)', 'Root'],
 ['Point_by_Point_Response_v3.docx', 'Response to editorial concerns', 'Root'],
 ['Supplementary/Table_S1_CIBERSORT.csv', 'CIBERSORT comparison estimates', 'Supplementary/'],
 ['Supplementary/Table_S2_qvalues.csv', 'Complete 12-test BH q values', 'Supplementary/'],
 ['Supplementary/Figures_Statistics_Before_After.csv', 'Figure/table statistic revision log', 'Supplementary/'],
 ['Supplementary/TRIPOD_AI_REMARK_Checklist.csv', 'Abbreviated reporting checklist', 'Supplementary/'],
 ['Code/README.md', 'Archive overview, environment, run order', 'Code/'],
 ['Code/PUBLISHING_STEPS.md', 'GitHub push and Zenodo DOI steps (internal)', 'Code/'],
 ['Code/DATA_SOURCES.md', 'Accessions and required derived tables', 'Code/'],
 ['Code/requirements.txt', 'Pinned Python dependencies', 'Code/'],
 ['Code/CITATION.cff', 'Citation metadata (DOI placeholder pending)', 'Code/'],
 ['Code/LICENSE', 'MIT licence (code only)', 'Code/'],
 ['Code/01_stats/compute_v3_stats.py', 'Incremental value, FDR and meta-analysis code', 'Code/01_stats/'],
 ['Code/02_figures/rebuild_figures_v3.py', 'Figure regeneration code', 'Code/02_figures/'],
 ['Code/03_build/build_v3_manuscript.py', 'Manuscript generation code', 'Code/03_build/'],
 ['Code/03_build/build_v3_deliverables.py', 'Submission-package generation code', 'Code/03_build/'],
 ['Code/outputs/v3_stats.json', 'Machine-readable v3 statistics', 'Code/outputs/'],
 ['Code/outputs/Table3_qvalues.csv', 'Table 3 q values', 'Code/outputs/'],
]

d = newdoc()
P(d, '\u6295\u7a3f\u6e05\u5355 / Submission Checklist', size=14, bold=True,
  align='center', after=8)
P(d, 'Frontiers in Immunology \u00b7 Cancer Immunity and Immunotherapy \u00b7 Original Research',
  size=10, align='center', after=10)
H(d, '\u4e00\u3001\u6587\u4ef6\u6e05\u5355')
t = d.add_table(rows=1, cols=3); t.style = 'Light Grid Accent 1'
for j, h in enumerate(['\u6587\u4ef6', '\u7528\u9014', '\u4f4d\u7f6e']):
    t.rows[0].cells[j].text = h
for fn, use, loc in FILES:
    c = t.add_row().cells
    c[0].text, c[1].text, c[2].text = fn, use, loc
P(d, '', size=6, after=8)

H(d, '\u4e8c\u3001\u671f\u520a\u683c\u5f0f\u5408\u89c4\u81ea\u68c0')
CHECKS = [
 ['Article type', 'Original Research', 'Manuscript, title page'],
 ['Abstract', 'Structured; 346 words (limit 350)', 'Manuscript_v3.docx'],
 ['Main text length', '4,515 words (limit 12,000)', 'Title page declaration'],
 ['Running title', 'MS4A1 marks B-cell-rich LUAD (4 / 5 words)', 'Running_Title.txt'],
 ['Figures / tables', '7 figures (limit 15); 4 tables; 1 supplementary table', 'Title page; Figures/; Tables_v3.docx'],
 ['Figure format', 'Single-panel TIFF, 300 dpi, 85 mm or 180 mm wide, LZW', 'Figures/'],
 ['Figure captions', 'Collected at the end of the manuscript, no embedded titles in images', 'Figure_Captions_v3.docx; manuscript'],
 ['Tables', 'Editable, three-line, placed at the end; single-paragraph note before each table', 'Tables_v3.docx; manuscript'],
 ['Section numbering', 'Removed; no standalone Conclusion section', 'Manuscript_v3.docx'],
 ['End-matter order', 'Data Availability \u2192 Ethics \u2192 Author Contributions \u2192 Funding \u2192 Acknowledgments \u2192 Conflict of Interest', 'Manuscript_v3.docx'],
 ['Equal contribution', '\u2020 symbol and standard Frontiers sentence', 'Title page'],
 ['Spelling', 'US English throughout (except quoted reference titles)', 'Manuscript_v3.docx'],
 ['Citations', '41 references; sequential, all cited, no gaps', 'Manuscript_v3.docx'],
 ['Reporting guideline', 'Abbreviated TRIPOD+AI / REMARK checklist', 'Supplementary/'],
 ['Scope statement', '%d / 200 words' % wc(SCOPE), 'Scope_Statement_v3.docx'],
]
t = d.add_table(rows=1, cols=3); t.style = 'Light Grid Accent 1'
for j, h in enumerate(['\u9879\u76ee', '\u72b6\u6001 / \u671f\u520a\u8981\u6c42', '\u4f4d\u7f6e']):
    t.rows[0].cells[j].text = h
for a, b, c_ in CHECKS:
    cells = t.add_row().cells
    cells[0].text, cells[1].text, cells[2].text = a, b, c_
P(d, '', size=6, after=8)

H(d, '\u4e09\u3001\u6295\u7a3f\u524d\u9700\u4f5c\u8005\u786e\u8ba4\u6216\u8865\u9f50\u7684\u4e8b\u9879')
TODO = [
 '\u5df2\u8865\u9f50\u4e24\u4f4d\u901a\u8baf\u4f5c\u8005 ORCID\uff08\u5df2\u901a\u8fc7\u6821\u9a8c\u4f4d\u4e0e ORCID \u516c\u5f00\u767b\u8bb0\u59d3\u540d\u53cc\u91cd\u6838\u5bf9\uff09\uff1aChuanqi Zhu 0000-0003-1104-5522\uff1bJianhong Xiao 0009-0000-8633-2767\u3002\u4f59\u4e94\u4f4d\u4f5c\u8005\u7684 ORCID \u4ecd\u9700\u8865\u9f50\uff08\u6295\u7a3f\u7cfb\u7edf\u9010\u4eba\u5fc5\u586b\uff09\u3002',
  '\u4ee3\u7801\u5df2\u6574\u7406\u4e3a git \u4ed3\u5e93\u5e76\u5b8c\u6210\u9996\u6b21\u63d0\u4ea4\uff08v1.0.0\uff09\uff0c\u542b README\u3001DATA_SOURCES\u3001requirements.txt\u3001CITATION.cff\u3001LICENSE\uff1b'
  '\u811a\u672c\u8def\u5f84\u5df2\u6539\u4e3a\u76f8\u5bf9\u8def\u5f84\uff0c\u8f93\u5165\u901a\u8fc7 MT_DATA / MT_RAW / MT_GEO \u73af\u5883\u53d8\u91cf\u6307\u5b9a\uff1b'
  '.gitignore \u5df2\u9ed8\u8ba4\u62e6\u622a\u4e2a\u4f53\u7ea7 TCGA \u8868\u4e0e\u539f\u59cb\u5927\u6587\u4ef6\uff0c\u4ed3\u5e93\u5185\u4ec5 13 \u4e2a\u4ee3\u7801\u4e0e\u6587\u6863\u6587\u4ef6\u3002'
  '\u4f46 GitHub \u63a8\u9001\u9700\u4f60\u63d0\u4f9b\u8d26\u53f7\uff08\u672c\u673a\u672a\u5b89\u88c5 gh\u3001\u4e5f\u65e0\u51ed\u636e\uff09\uff0c\u63a8\u9001\u540e\u767b\u5f55 Zenodo \u5f52\u6863\u5373\u5f97\u56fa\u5b9a\u7248\u672c DOI\u3002',
 '\u82e5\u7f16\u8f91\u90e8\u8981\u6c42 Figure 1 \u5b8c\u5168\u91cd\u8dd1\uff0c\u9700\u63d0\u4f9b\u539f ESTIMATE ImmuneScore/StromalScore \u5206\u6570\u4e0e\u5bf9\u5e94\u751f\u5b58\u6570\u636e\u3002',
 '\u8865\u9f50\u63a2\u7d22\u6027\u63d0\u540d\u6d41\u7a0b\u7684\u539f\u59cb\u53c2\u6570\uff08GeneCards \u68c0\u7d22\u8bcd\u3001DEG \u9608\u503c\u3001STRING \u7f6e\u4fe1\u5ea6\u3001LASSO \u4e8c\u5206\u7c7b\u7ec8\u70b9\u4e0e \u03bb \u89c4\u5219\u7b49\uff09\uff0c\u5426\u5219\u4fdd\u7559\u73b0\u6709 "\u63a2\u7d22\u6027\u3001\u4e0d\u62a5\u544a\u6a21\u578b\u6027\u80fd" \u58f0\u660e\u3002',
 '\u5982\u9700\u6ee1\u8db3 TRIPOD+AI \u5b8c\u6574\u6761\u76ee\uff0c\u8865 time-dependent AUC(t)\u3001\u6821\u51c6\u4e0e\u51b3\u7b56\u66f2\u7ebf\uff0c\u5e76\u4e0e\u5df2\u53d1\u8868 B \u7ec6\u80de/TLS \u7b7e\u540d\u540c\u53f0\u5bf9\u6bd4\u3002',
 '\u6700\u7ec8\u6821\u6837\u9636\u6bb5\u786e\u8ba4\u662f\u5426\u9700\u884c\u53f7\u4e0e\u53cc\u500d\u884c\u8ddd\u6392\u7248\uff0c\u4ee5\u53ca\u56fe\u5185\u6700\u5c0f\u5b57\u53f7 \u2265 8 pt\u3002',
 '\u786e\u8ba4 2026 \u5e74\u5728\u7ebf/\u5f85\u520a\u6761\u76ee\uff08\u5982 Cancer Pathog Ther \u6761\u76ee\uff09\u7684\u5377\u671f\u9875\u7801\u4e0e DOI \u5e74\u4efd\u6bb5\u662f\u5426\u5df2\u66f4\u65b0\u3002',
]
for i, t_ in enumerate(TODO, 1):
    P(d, '%d. %s' % (i, t_), size=10, align='justify', spacing=1.3, after=5)
d.save(os.path.join(BASE, 'Submission_Checklist_v3.docx'))
print('saved Submission_Checklist_v3.docx')
print('ALL DELIVERABLES DONE')
