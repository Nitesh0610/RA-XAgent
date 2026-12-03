#!/usr/bin/env python3
"""Builds the IJPE manuscript (.docx). Every {KEY} is filled from results/results.json;
missing keys stay as yellow [KEY] placeholders.
Usage: python build_paper.py   ->  RA-XAgent_IJPE_manuscript.docx"""
import json, os, re, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_TAB_ALIGNMENT, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
RJ = os.path.join(HERE, "results", "results.json")
R = json.load(open(RJ)) if os.path.exists(RJ) else {}
if R.get("_SYNTHETIC"):
    sys.exit("results.json comes from --synthetic smoke test. Run `python agentic_fin.py` on real data first.")
FIG = os.path.join(HERE, "figures")
OUT = os.path.join(HERE, "RA-XAgent_IJPE_manuscript.docx")
FONT = "Times New Roman"
MISSING = set()
SS = re.compile(r"(\^\{[^}]*\}|_\{[^}]*\}|(?<=(?<![A-Za-z0-9_])[A-Za-z\u03b1-\u03c9\u0302\u0303\u0304\u00b2])_[a-z](?![A-Za-z0-9_]))")

# ------------------------------------------------------------------ references (numbered by first citation)
REFS = {
 "fama": 'E. F. Fama, "Efficient Capital Markets: A Review of Theory and Empirical Work," The Journal of Finance, Vol. 25, No. 2, pp. 383-417, 1970',
 "gu": 'S. Gu, B. Kelly, and D. Xiu, "Empirical Asset Pricing via Machine Learning," The Review of Financial Studies, Vol. 33, No. 5, pp. 2223-2273, 2020',
 "krauss": 'C. Krauss, X. A. Do, and N. Huck, "Deep Neural Networks, Gradient-Boosted Trees, Random Forests: Statistical Arbitrage on the S&P 500," European Journal of Operational Research, Vol. 259, No. 2, pp. 689-702, 2017',
 "fischer": 'T. Fischer and C. Krauss, "Deep Learning with Long Short-Term Memory Networks for Financial Market Predictions," European Journal of Operational Research, Vol. 270, No. 2, pp. 654-669, 2018',
 "rudin": 'C. Rudin, "Stop Explaining Black Box Machine Learning Models for High Stakes Decisions and Use Interpretable Models Instead," Nature Machine Intelligence, Vol. 1, No. 5, pp. 206-215, 2019',
 "euact": 'European Union, "Regulation (EU) 2024/1689 Laying Down Harmonised Rules on Artificial Intelligence (Artificial Intelligence Act)," Official Journal of the European Union, L series, 2024',
 "yao": 'S. Yao, J. Zhao, D. Yu, N. Du, I. Shafran, K. Narasimhan, and Y. Cao, "ReAct: Synergizing Reasoning and Acting in Language Models," in Proceedings of the 11th International Conference on Learning Representations, Kigali, Rwanda, 2023',
 "wooldridge": 'M. Wooldridge and N. R. Jennings, "Intelligent Agents: Theory and Practice," The Knowledge Engineering Review, Vol. 10, No. 2, pp. 115-152, 1995',
 "tradingagents": 'Y. Xiao, E. Sun, D. Luo, and W. Wang, "TradingAgents: Multi-Agents LLM Financial Trading Framework," arXiv preprint arXiv:2412.20138, 2024',
 "finmem": 'Y. Yu, H. Li, Z. Chen, Y. Jiang, Y. Li, D. Zhang, R. Liu, J. W. Suchow, and K. Khashanah, "FinMem: A Performance-Enhanced LLM Trading Agent with Layered Memory and Character Design," arXiv preprint arXiv:2311.13743, 2023',
 "krishna": 'S. Krishna, T. Han, A. Gu, J. Pombra, S. Jabbari, S. Wu, and H. Lakkaraju, "The Disagreement Problem in Explainable Machine Learning: A Practitioner\'s Perspective," arXiv preprint arXiv:2202.01602, 2022',
 "kumar": 'N. Kumar and K. Madan, "A Novel Hybrid MLP-Decision Tree Architecture for Student Performance Prediction," International Journal of Information Technology, 2025, https://doi.org/10.1007/s41870-025-03003-z',
 "patel": 'J. Patel, S. Shah, P. Thakkar, and K. Kotecha, "Predicting Stock and Stock Price Index Movement Using Trend Deterministic Data Preparation and Machine Learning Techniques," Expert Systems with Applications, Vol. 42, No. 1, pp. 259-268, 2015',
 "sezer": 'O. B. Sezer, M. U. Gudelek, and A. M. Ozbayoglu, "Financial Time Series Forecasting with Deep Learning: A Systematic Literature Review: 2005-2019," Applied Soft Computing, Vol. 90, Article 106181, 2020',
 "friedman": 'J. H. Friedman, "Greedy Function Approximation: A Gradient Boosting Machine," The Annals of Statistics, Vol. 29, No. 5, pp. 1189-1232, 2001',
 "ke": 'G. Ke, Q. Meng, T. Finley, T. Wang, W. Chen, W. Ma, Q. Ye, and T.-Y. Liu, "LightGBM: A Highly Efficient Gradient Boosting Decision Tree," in Proceedings of Advances in Neural Information Processing Systems 30, pp. 3146-3154, Long Beach, USA, 2017',
 "harvey": 'C. R. Harvey, Y. Liu, and H. Zhu, "... and the Cross-Section of Expected Returns," The Review of Financial Studies, Vol. 29, No. 1, pp. 5-68, 2016',
 "lopez": 'M. Lopez de Prado, "Advances in Financial Machine Learning," Wiley, Hoboken, 2018',
 "baileylp": 'D. H. Bailey and M. Lopez de Prado, "The Deflated Sharpe Ratio: Correcting for Selection Bias, Backtest Overfitting, and Non-Normality," The Journal of Portfolio Management, Vol. 40, No. 5, pp. 94-107, 2014',
 "arrieta": 'A. Barredo Arrieta, N. Diaz-Rodriguez, J. Del Ser, A. Bennetot, S. Tabik, A. Barbado, S. Garcia, S. Gil-Lopez, D. Molina, R. Benjamins, R. Chatila, and F. Herrera, "Explainable Artificial Intelligence (XAI): Concepts, Taxonomies, Opportunities and Challenges toward Responsible AI," Information Fusion, Vol. 58, pp. 82-115, 2020',
 "lundberg": 'S. M. Lundberg and S.-I. Lee, "A Unified Approach to Interpreting Model Predictions," in Proceedings of Advances in Neural Information Processing Systems 30, pp. 4765-4774, Long Beach, USA, 2017',
 "ribeiro": 'M. T. Ribeiro, S. Singh, and C. Guestrin, "\'Why Should I Trust You?\': Explaining the Predictions of Any Classifier," in Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining, pp. 1135-1144, San Francisco, USA, 2016',
 "bussmann": 'N. Bussmann, P. Giudici, D. Marinelli, and J. Papenbrock, "Explainable Machine Learning in Credit Risk Management," Computational Economics, Vol. 57, No. 1, pp. 203-216, 2021', 
 "hooker": 'S. Hooker, D. Erhan, P.-J. Kindermans, and B. Kim, "A Benchmark for Interpretability Methods in Deep Neural Networks," in Proceedings of Advances in Neural Information Processing Systems 32, pp. 9737-9748, Vancouver, Canada, 2019',
 "alvarez": 'D. Alvarez-Melis and T. S. Jaakkola, "On the Robustness of Interpretability Methods," arXiv preprint arXiv:1806.08049, 2018',    
 "deng": 'Y. Deng, F. Bao, Y. Kong, Z. Ren, and Q. Dai, "Deep Direct Reinforcement Learning for Financial Signal Representation and Trading," IEEE Transactions on Neural Networks and Learning Systems, Vol. 28, No. 3, pp. 653-664, 2017', 
 "finrl": 'X.-Y. Liu, H. Yang, Q. Chen, R. Zhang, L. Yang, B. Xiao, and C. D. Wang, "FinRL: A Deep Reinforcement Learning Library for Automated Stock Trading in Quantitative Finance," arXiv preprint arXiv:2011.09607, 2020',
 "artzner": 'P. Artzner, F. Delbaen, J.-M. Eber, and D. Heath, "Coherent Measures of Risk," Mathematical Finance, Vol. 9, No. 3, pp. 203-228, 1999',
 "rockafellar": 'R. T. Rockafellar and S. Uryasev, "Optimization of Conditional Value-at-Risk," Journal of Risk, Vol. 2, No. 3, pp. 21-41, 2000',
 "riskmetrics": 'J.P. Morgan/Reuters, "RiskMetrics - Technical Document," 4th Edition, Morgan Guaranty Trust Company, New York, 1996', 
 "moreira": 'A. Moreira and T. Muir, "Volatility-Managed Portfolios," The Journal of Finance, Vol. 72, No. 4, pp. 1611-1644, 2017',
 "koenker": 'R. Koenker and G. Bassett, "Regression Quantiles," Econometrica, Vol. 46, No. 1, pp. 33-50, 1978',
 "kupiec": 'P. H. Kupiec, "Techniques for Verifying the Accuracy of Risk Measurement Models," The Journal of Derivatives, Vol. 3, No. 2, pp. 73-84, 1995', 
 "guo": 'C. Guo, G. Pleiss, Y. Sun, and K. Q. Weinberger, "On Calibration of Modern Neural Networks," in Proceedings of the 34th International Conference on Machine Learning, pp. 1321-1330, Sydney, Australia, 2017',
 "zadrozny": 'B. Zadrozny and C. Elkan, "Transforming Classifier Scores into Accurate Multiclass Probability Estimates," in Proceedings of the 8th ACM SIGKDD International Conference on Knowledge Discovery and Data Mining, pp. 694-699, Edmonton, Canada, 2002',
 "brier": 'G. W. Brier, "Verification of Forecasts Expressed in Terms of Probability," Monthly Weather Review, Vol. 78, No. 1, pp. 1-3, 1950',
 "politis": 'D. N. Politis and J. P. Romano, "The Stationary Bootstrap," Journal of the American Statistical Association, Vol. 89, No. 428, pp. 1303-1313, 1994',
 "ledoit": 'O. Ledoit and M. Wolf, "Robust Performance Hypothesis Testing with the Sharpe Ratio," Journal of Empirical Finance, Vol. 15, No. 5, pp. 850-859, 2008',
 "ding": 'H. Ding, Y. Li, J. Wang, H. Chen, D. Guo, and Y. Zhang, "Large Language Model Agent in Financial Trading: A Survey," arXiv preprint arXiv:2408.06361, 2024',
 "cerne": 'J. Cerneviciene and A. Kabasinskas, "Explainable Artificial Intelligence (XAI) in Finance: A Systematic Literature Review," Artificial Intelligence Review, Vol. 57, Article 216, 2024',
 "kellyvc": 'B. Kelly, S. Malamud, and K. Zhou, "The Virtue of Complexity in Return Prediction," The Journal of Finance, Vol. 79, No. 1, pp. 459-503, 2024',
 "romano": 'Y. Romano, E. Patterson, and E. Candes, "Conformalized Quantile Regression," in Proceedings of Advances in Neural Information Processing Systems 32, pp. 3543-3553, Vancouver, Canada, 2019',
 "sklearn": 'F. Pedregosa, G. Varoquaux, A. Gramfort, V. Michel, B. Thirion, O. Grisel, et al., "Scikit-learn: Machine Learning in Python," Journal of Machine Learning Research, Vol. 12, pp. 2825-2830, 2011',
}

ORDER = []


def cite(m):
    nums = []
    for k in [x.strip() for x in m.group(1).split(",")]:
        if k not in REFS:
            raise KeyError(k)
        if k not in ORDER:
            ORDER.append(k)
        nums.append(ORDER.index(k) + 1)
    nums.sort(); parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        parts.append(str(nums[i]) if j == i else (f"{nums[i]}-{nums[j]}" if j > i + 1 else f"{nums[i]},{nums[j]}"))
        i = j + 1
    return "[" + ",".join(parts) + "]"


# ------------------------------------------------------------------ docx helpers (IJPE template)
SHORT_TITLE = "Explainable and Risk-Aware Agentic AI for Financial Decision Support"
AUTHORS_SHORT = "Nitesh Kaushik, Parveen Singla and Pankaj Kr. Varshney"
BLANK = Pt(11.5)                     # one empty 10-pt line, as required between paragraphs/objects
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)                       # A4
sec.left_margin = sec.right_margin = Cm(2.29)
sec.top_margin, sec.bottom_margin = Cm(2.5), Cm(2.2)
sec.header_distance, sec.footer_distance = Cm(1.6), Cm(1.0)
TW = 21.0 - 2 * 2.29
st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.space_after = Pt(0); st.paragraph_format.space_before = Pt(0); st.paragraph_format.line_spacing = 1.0
sec.different_first_page_header_footer = True
doc.settings.odd_and_even_pages_header_footer = True
_first_para_next = [True]            # first paragraph after a heading is not indented


def add_runs(p, text, size=None, italic=False, bold=False, hl_ok=True):
    """{KEY} -> result value or yellow placeholder; [[...]] -> yellow author placeholder; *x* -> italic."""
    text = re.sub(r"\[@([^\]]+)\]", cite, text)
    for tok in re.split(r"(\{[NS]_[A-Z0-9_]+\}|\[\[[^\]]+\]\]|\*[^*]+\*)", text):
        if not tok:
            continue
        hl, it = False, italic
        if tok.startswith("{") and tok.endswith("}"):
            k = tok[1:-1]
            if k in R:
                tok = R[k]
            else:
                MISSING.add(k); tok = f"[{k}]"; hl = True
        elif tok.startswith("[["):
            tok = "[" + tok[2:-2] + "]"; hl = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            tok = tok[1:-1]; it = True
        for idx, part in enumerate(SS.split(tok) if not hl else [tok]):
            if not part:
                continue
            sub = sup = False
            if idx % 2 == 1:
                if part.startswith("^{"): part, sup = part[2:-1], True
                elif part.startswith("_{"): part, sub = part[2:-1], True
                else: part, sub = part[1:], True
            r = p.add_run(part); r.italic = it; r.bold = bold
            r.font.subscript, r.font.superscript = sub or None, sup or None
            if size: r.font.size = Pt(size)
            if hl and hl_ok: r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return p


def para(text, size=10, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=None, indent=None, italic=False, bold=False):
    """Body paragraph: 10 pt, single spacing, empty line after; first paragraph of a section not indented,
    later paragraphs indented 0.63 cm (IJPE template)."""
    p = doc.add_paragraph(); p.alignment = align
    pf = p.paragraph_format; pf.space_before = Pt(before); pf.space_after = BLANK if after is None else Pt(after)
    if indent is None:
        indent = not _first_para_next[0]
    if indent: pf.first_line_indent = Cm(0.63)
    _first_para_next[0] = False
    return add_runs(p, text, size, italic, bold)


def heading(text, level=1):
    """Section: 'n. Title' bold 10 pt; sub-section: 'n.m. Title' italic 10 pt; empty line above and below."""
    if level == 2:
        text = re.sub(r"^(\d+\.\d+)\s", r"\1. ", text)
    p = doc.add_paragraph(); pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.keep_with_next = Pt(0), BLANK, True
    r = p.add_run(text); r.font.size = Pt(10)
    if level == 1: r.bold = True
    else: r.italic = True
    _first_para_next[0] = True
    return p


def equation(expr, num):
    p = doc.add_paragraph(); pf = p.paragraph_format; pf.space_before, pf.space_after = Pt(0), BLANK
    pf.tab_stops.add_tab_stop(Cm(TW / 2), WD_TAB_ALIGNMENT.CENTER); pf.tab_stops.add_tab_stop(Cm(TW), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t"); add_runs(p, expr, italic=True); p.add_run(f"\t({num})")
    _first_para_next[0] = True


def bullets(items):
    for k, it in enumerate(items, 1):
        p = doc.add_paragraph(); pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent, pf.space_after = Cm(0.63), Cm(0), BLANK
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_runs(p, f"({k}) " + it)
    _first_para_next[0] = False


def set_border(cell, **kw):
    tcPr = cell._tc.get_or_add_tcPr(); b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders"); tcPr.append(b)
    for edge, sz in kw.items():
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz)); e.set(qn("w:color"), "000000"); b.append(e)


def caption(text, before=0, after=0):
    """'Table n. Text' / 'Figure n. Text', 8 pt, centred, plain (IJPE template)."""
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(after)
    p.paragraph_format.keep_with_next = True
    add_runs(p, text, size=8)
    return p


def table(cap, header, rows, widths, size=8, group_rows=(), note=None, left_cols=(0,)):
    caption(cap)                                   # title directly above the table, no empty line
    scale = min(1.0, (TW - 0.2) / sum(widths)); widths = [w * scale for w in widths]
    t = doc.add_table(rows=1 + len(rows), cols=len(header)); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr; lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    for j, gc in enumerate(t._tbl.tblGrid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths[j] * 567)))
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            c = t.cell(i, j); c.width = Cm(widths[j])
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (j in left_cols and i > 0) or j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = i < len(rows) or bool(note)
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0.5)
            add_runs(p, str(val), size=size, italic=((i - 1) in group_rows))
            set_border(c, top=4, bottom=4, left=4, right=4)          # full grid, as in the IJPE sample table
            if j == 0:
                trPr = t.rows[i]._tr.get_or_add_trPr(); cs = OxmlElement("w:cantSplit"); trPr.append(cs)
                if i == 0: th = OxmlElement("w:tblHeader"); trPr.append(th)
    if note:
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = BLANK
        add_runs(p, note, size=8)
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(0)
    _first_para_next[0] = False


def figure(fname, cap, width):
    path = os.path.join(FIG, fname)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    if os.path.exists(path):
        p.add_run().add_picture(path, width=Cm(width))
    else:
        r = p.add_run(f"[{fname} - generated by agentic_fin.py]"); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    caption(cap, before=0, after=11.5)              # title directly below the figure, then an empty line
    _first_para_next[0] = False


def hfield(p, instr, size=8):
    for t_, txt in (("begin", None), (None, instr), ("end", None)):
        run = p.add_run()
        if t_:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), t_); run._r.append(e)
        else:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt; run._r.append(e)
        run.font.size = Pt(size)


def rule(p, edge="bottom"):
    pPr = p._p.get_or_add_pPr(); b = OxmlElement("w:pBdr"); e = OxmlElement(f"w:{edge}")
    for a, v in (("val", "single"), ("sz", "6"), ("color", "000000"), ("space", "4")):
        e.set(qn(f"w:{a}"), v)
    b.append(e); pPr.append(b)


# ---- headers and footers (first page / odd / even)
fh = sec.first_page_header; fh.is_linked_to_previous = False; fh.paragraphs[0].add_run("")   # empty first-page header (journal adds its masthead at publication)
ff = sec.first_page_footer
p = ff.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run("* Corresponding author."); r.font.size = Pt(8)
p = ff.add_paragraph(); r = p.add_run("E-mail address: "); r.italic = True; r.font.size = Pt(8)
add_runs(p, "niteshkaushik007@gmail.com (N. Kaushik)", size=8)
# odd pages: paper title (italic, centred) + page number on the right
p = sec.header.paragraphs[0]; p.paragraph_format.space_after = Pt(12)
p.paragraph_format.tab_stops.add_tab_stop(Cm(TW / 2), WD_TAB_ALIGNMENT.CENTER)
p.paragraph_format.tab_stops.add_tab_stop(Cm(TW), WD_TAB_ALIGNMENT.RIGHT)
p.add_run("\t"); r = p.add_run(SHORT_TITLE); r.italic = True; r.font.size = Pt(8); p.add_run("\t"); hfield(p, "PAGE")
# even pages: page number on the left + author names (italic, centred)
p = sec.even_page_header.paragraphs[0]; p.paragraph_format.space_after = Pt(12)
p.paragraph_format.tab_stops.add_tab_stop(Cm(TW / 2), WD_TAB_ALIGNMENT.CENTER)
hfield(p, "PAGE"); p.add_run("\t"); add_runs(p, AUTHORS_SHORT, size=8, italic=True)

# ================================================================== FRONT MATTER
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(12)
r = p.add_run("Explainable and Risk-Aware Agentic AI for Financial Decision Support: Evidence from NIFTY 50 and S&P 500")
r.font.size = Pt(17)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(6)
add_runs(p, "Nitesh Kaushik^{a,*}, Parveen Singla^{a} and Pankaj Kr. Varshney^{b}", size=13)
for lab, aff in (("a", "Amity School of Engineering and Technology, Amity University Haryana, Gurugram, 122413, India"),
                 ("b", "Department of Computer Science, Institute of Information Technology and Management (IITM), GGSIPU, Janakpuri, New Delhi, 110058, India")):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_runs(p, "^{" + lab + "}" + aff, size=8, italic=True)
p = doc.add_paragraph(); r = p.add_run(" "); r.font.size = Pt(8)          # empty line, size 8
rule(p, "bottom")
p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(6)
r = p.add_run("Abstract"); r.bold = True; r.font.size = Pt(9)
p = doc.add_paragraph(); r = p.add_run(" "); r.font.size = Pt(10)

ABSTRACT = ("Machine-learning signals for equity-index allocation are rarely deployable as they stand: practitioners and "
 "regulators require decisions that can be audited and safeguards that bound losses when models fail. This paper proposes "
 "RA-XAgent, an explainable and risk-aware agentic decision-support framework in which perception, forecasting, risk, explanation "
 "and governor agents turn daily market data into an auditable exposure decision. The risk agent provides a conformalized quantile "
 "value-at-risk, volatility targeting and a drawdown circuit breaker; the explanation agent computes local occlusion attributions and, "
 "as a new control signal, the agreement between the rationales of a gradient-boosted tree ensemble and a multilayer perceptron, so "
 "that a bearish forecast may cut exposure only when both learners agree on why. The framework is evaluated on NIFTY 50 and S&P 500 "
 "daily data with a nested walk-forward design (settings chosen on 2011-2014, test 2015-2025), net of costs, against buy-and-hold, "
 "trend-following, stand-alone ML signals and volatility targeting, using block-bootstrap tests, Kupiec back-tests, ablations, "
 "sensitivity and stress analyses and a fresh 2026 hold-out. RA-XAgent cut maximum drawdown from {N_T_BH_MDD} to {N_T_RAX_MDD} "
 "(NIFTY 50) and from {S_T_BH_MDD} to {S_T_RAX_MDD} (S&P 500), achieved valid 95% VaR coverage (Kupiec p = {N_X_KUPIEC} and "
 "{S_X_KUPIEC}), and its explanation-agreement gate raised the Sharpe ratio over the same system without it (p = {N_A_NOXAI_P} and "
 "{S_A_NOXAI_P}). Sharpe ratios ({N_T_RAX_SR} and {S_T_RAX_SR}) were matched by plain volatility targeting, so the value of the agents lies "
 "in validated risk estimates, auditable decisions and explanation-aware gating rather than in higher returns.")
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
add_runs(p, ABSTRACT, size=9)
p = doc.add_paragraph(); r = p.add_run(" "); r.font.size = Pt(10)
p = doc.add_paragraph()
r = p.add_run("Keywords:"); r.italic = True; r.font.size = Pt(8)
add_runs(p, " agentic AI; explainable AI; risk management; value-at-risk; conformal prediction; decision support systems; NIFTY 50; S&P 500", size=8)
p = doc.add_paragraph(); r = p.add_run(" "); r.font.size = Pt(8)
rule(p, "bottom")
p = doc.add_paragraph(); r = p.add_run(" "); r.font.size = Pt(10)

# ================================================================== 1 INTRODUCTION
heading("1. Introduction")
para("Forecasting the direction of an equity index is one of the most studied, and most disputed, problems in quantitative finance. "
 "The efficient-market view holds that predictable patterns are quickly competed away [@fama], yet a large body of evidence shows that "
 "machine-learning (ML) models extract modest but economically relevant signals from price, volatility and momentum information "
 "[@gu,krauss,fischer]. In practice, however, the accuracy of a classifier is only one ingredient of a decision. A portfolio manager who "
 "acts on a model must also know *why* the model recommends a position, *how much* can be lost if it is wrong, and *when* its "
 "recommendation should be overruled. Black-box predictions without such guarantees are difficult to defend before an investment "
 "committee or a regulator [@rudin], and recent regulation explicitly classifies many AI systems used in finance as high-risk, demanding "
 "transparency, human oversight and robustness [@euact].", indent=False)
para("Agentic AI offers a natural way to organise these requirements. An agent is a goal-directed component that perceives its "
 "environment, reasons with tools and acts, and multi-agent systems split a complex task across specialised agents that check one "
 "another [@wooldridge,yao]. Large-language-model (LLM) agents have recently been applied to trading, where analyst, trader and risk "
 "roles debate a decision in natural language [@tradingagents,finmem]. Their rationales, however, are generated "
 "text whose faithfulness is not verified, while classical ML trading studies treat explanation, if at all, as a post-hoc report.")
para("Three gaps follow. First, explanations are rarely *used*: attribution methods are computed after a model is trained, while the "
 "well-documented disagreement between explainers and models [@krishna] is ignored at decision time. Second, risk is usually reduced to "
 "a single metric reported after back-testing rather than enforced, auditable rules inside the decision loop. Third, evidence comes "
 "overwhelmingly from the United States [@ding]; emerging markets such as India, with different volatility regimes and transaction costs, are "
 "seldom evaluated under the same protocol as a developed market [@patel,sezer].")
para("This paper addresses these gaps with RA-XAgent, an explainable and risk-aware agentic framework for daily equity-index "
 "decision support. Its contributions are as follows:")
bullets([
 "A five-agent architecture (perception, forecasting, risk, explanation and governor agents) that converts market data into a bounded "
 "exposure decision and logs a natural-language *decision card* for every trading day, giving a complete audit trail.",
 "An *explanation-agreement gate*: the cosine agreement between the local attributions of two heterogeneous learners (gradient-boosted "
 "trees and a multilayer perceptron) decides whether a bearish forecast is allowed to act: a forecast whose two rationales conflict is "
 "ignored, turning the explainer-disagreement problem into a reliability safeguard.",
 "A layered risk agent that combines isotonic probability calibration, a conditional 95% value-at-risk (VaR) from conformalized quantile "
 "gradient boosting with valid out-of-sample coverage, volatility targeting and a drawdown circuit breaker, framing financial decision support as a "
 "performability problem in which the quality of the decision process, not only point accuracy, is measured.",
 "A cost-aware, nested walk-forward comparison on NIFTY 50 and S&P 500 (settings chosen on 2011-2014, test 2015-2025) with block-bootstrap significance "
 "tests, a volatility-targeting baseline, ablations of each agent, sensitivity analysis, explanation-faithfulness and stability "
 "metrics and stress-period analysis, released as open code.",
])

# ================================================================== 2 RELATED WORK
heading("2. Related Work")
heading("2.1 Machine Learning for Equity-Index Prediction", 2)
para("Gradient-boosted trees [@friedman,ke] and neural networks dominate return-direction prediction: ensembles performed best for "
 "statistical arbitrage on S&P 500 constituents [@krauss], LSTM networks added further gains [@fischer], and trees and networks capture "
 "non-linear interactions that linear models miss [@gu,kellyvc]. For India, Patel et al. [@patel] predicted the CNX Nifty and Sensex "
 "with ANN, SVM, random forest and naive Bayes models. Back-test overfitting inflates reported performance unless strict out-of-sample "
 "protocols and significance tests are used [@harvey,lopez,baileylp], and most studies still report accuracy rather than risk-adjusted, "
 "cost-aware outcomes [@sezer].", indent=False)
heading("2.2 Explainable AI in Finance", 2)
para("Explainable AI (XAI) aims to make model behaviour intelligible [@arrieta]. SHAP [@lundberg] and LIME [@ribeiro] are the most "
 "common attribution methods and have been used, for example, in credit-risk scoring [@bussmann,cerne]. Interpretability should be "
 "evaluated rigorously, e.g. by removal-based faithfulness tests [@hooker]; explainers "
 "often disagree [@krishna], and post-hoc explanations of black boxes can mislead in high-stakes settings [@rudin]. We are not aware of "
 "financial studies that use explanation agreement as an input to the decision rule.", indent=False)
heading("2.3 Agentic and Multi-Agent AI for Trading", 2)
para("Agents are autonomous components that perceive, deliberate and act [@wooldridge]. Reinforcement-learning traders "
 "[@deng,finrl] are hard to explain and sensitive to non-stationarity. LLM agents add language reasoning and tool use "
 "[@yao] on top of financial language models; TradingAgents [@tradingagents] and FinMem [@finmem] "
 "assign analyst, trader and risk roles to LLMs, as surveyed in [@ding]. Their explanations are generated text and their decisions are "
 "stochastic and costly to reproduce over long back-tests.", indent=False)
heading("2.4 Risk-Aware Decision Making", 2)
para("Coherent risk measures [@artzner] and conditional VaR [@rockafellar] bound tail losses. Exponentially weighted [@riskmetrics] "
 "volatility forecasts underpin volatility targeting, which can raise risk-adjusted returns [@moreira]. Quantile "
 "regression [@koenker] estimates conditional VaR directly, conformalized quantile regression adds a distribution-free coverage "
 "guarantee [@romano], and the Kupiec test [@kupiec] checks coverage. Probability calibration "
 "[@guo] makes predicted probabilities usable as confidence levels. Table 1 positions this study against prior work.", indent=False)
Y, N_, P_ = "Yes", "No", "Partial"
table("Table 1. Comparison of representative studies with the proposed RA-XAgent",
      ["Study", "Market(s)", "Model family", "Agentic", "XAI used", "Explicit risk layer", "Calibration", "Cross-market"],
      [["Patel et al. [@patel]", "India", "ANN, SVM, RF, NB", N_, N_, N_, N_, N_],
       ["Krauss et al. [@krauss]", "US", "DNN, GBT, RF", N_, N_, N_, N_, N_],
       ["FinRL [@finrl]", "US", "Deep RL", "RL agent", N_, P_, N_, N_],
       ["FinMem [@finmem]", "US", "LLM agent", Y, "Text", P_, N_, N_],
       ["TradingAgents [@tradingagents]", "US", "LLM multi-agent", Y, "Text", "LLM role", N_, N_],
       ["RA-XAgent (this study)", "India, US", "LR + GBM + MLP", Y, "In the loop", "VaR, vol, DD", "Isotonic", Y]],
      [3.3, 1.5, 2.2, 1.4, 1.7, 2.1, 1.9, 1.8], size=7.5)

# ================================================================== 3 METHODOLOGY
heading("3. Methodology")
heading("3.1 Problem Formulation", 2)
para("Let P_t be the closing level of an index on trading day t and r_{t+1} = P_{t+1}/P_t - 1 the next-day simple return. At the "
 "close of day t the system observes a feature vector x_t built only from information available up to t and chooses an exposure "
 "w_{t} in [0, 1] (no leverage or short selling, which reflects the constraints of most index investors in India). The "
 "net portfolio return with proportional transaction cost c is", indent=False)
equation("R_{t+1} = w_t r_{t+1} − c |w_t − w_{t−1}|", 1)
para("The system is judged as a performability problem: by the calibration, tail risk and traceability of its decisions under "
 "changing conditions as well as by its average outcome.", indent=False)
heading("3.2 Architecture Overview", 2)
para("Figure 1 shows the architecture. Five deterministic, tool-based agents run in sequence every day and pass structured messages, "
 "so every decision can be reproduced exactly and each rationale is computed from the model rather than generated about it.", indent=False)
figure("fig1_architecture.png", "Figure 1. Architecture of the proposed RA-XAgent framework", 13.5)
heading("3.3 Perception Agent", 2)
para("The perception agent cleans the price and volatility-index series and computes 13 features in five families: short-horizon "
 "returns (log returns at t and t\u22121 and over 5 days), momentum (21- and 63-day price change), volatility (21-day realised volatility "
 "and the 5/63-day volatility ratio), oscillators and trend (14-day RSI, 21-day z-score, 50/200-day moving-average ratio and drawdown "
 "from the 252-day high) and implied volatility (India VIX or CBOE VIX level and its 5-day change). All rolling statistics end at day t, "
 "which prevents look-ahead bias; if more than 20% of implied-volatility values were missing, a realised-volatility proxy would be used.", indent=False)
heading("3.4 Forecasting Agent", 2)
para("The forecasting agent estimates p_t = Pr(r_{t+1} > 0 | x_t) with three heterogeneous learners: an L2-regularised logistic "
 "regression (LR), a histogram-based gradient-boosted tree classifier (GBM) [@friedman,ke] and a two-layer multilayer perceptron (MLP). "
 "Combining a linear, a tree-based and a neural learner diversifies inductive biases, and hybrid neural-tree combinations have been "
 "shown to outperform their individual components in other prediction tasks [@kumar]. Each training window is split chronologically: the "
 "first 80% is used for fitting and the last 20% for calibration. The ensemble probability is mapped through an isotonic regression g "
 "fitted on the calibration block [@zadrozny], so that a stated probability can be read as a frequency [@guo]:", indent=False)
equation("p̂_{t} = (1/3) Σ_{m} p_t^{(m)},     p̃_{t} = g(p̂_{t}),   g = argmin_{g monotone} Σ_{i} (y_i − g(p̂_{i}))²", 2)
heading("3.5 Risk Agent", 2)
para("The risk agent produces three independent risk views. (i) A conditional one-day 95% VaR is estimated by a gradient-boosted "
 "quantile regressor [@koenker] that minimises the pinball loss", indent=False)
equation("ρ_{τ}(u) = u (τ − 1{u < 0}),   τ = 0.05,   VaR_{t} = q̂_{0.05}(x_t)", 3)
para("Quantile regression on a non-stationary series need not achieve its nominal coverage, so the estimate is conformalized "
 "[@romano]: the quantile model is fitted on the first 80% of the training window, conformity scores E_{i} = q\u0302_{0.05}(x_{i}) \u2212 r_{i+1} "
 "are computed on the calibration block, and the forecast is shifted by their empirical 95% quantile c,", indent=False)
equation("VaR_{t} = q\u0302_{0.05}(x_{t}) \u2212 c,   c = Q_{0.95}({E_{i}})", 4)
para("(ii) Volatility is forecast with the RiskMetrics exponentially weighted moving average [@riskmetrics]", indent=False)
equation("\u03c3^{2}_{t} = \u03bb \u03c3^{2}_{t\u22121} + (1 \u2212 \u03bb) r^{2}_{t},   \u03bb = 0.94", 5)
para("and (iii) the running drawdown of the strategy itself is monitored. VaR coverage is validated out of sample with the Kupiec "
 "proportion-of-failures test [@kupiec]: with n days and x violations of the VaR, the statistic", indent=False)
equation("LR_{POF} = −2 ln[(1−α)^{n−x} α^{x}] + 2 ln[(1−x/n)^{n−x} (x/n)^{x}]  ~  χ^{2}(1)", 6)
para("tests whether the violation rate equals α = 0.05. A well-specified risk agent is a prerequisite for trusting the risk gates "
 "applied by the governor.", indent=False)
heading("3.6 Explanation Agent", 2)
para("For each model m and feature j, the explanation agent computes a local occlusion attribution, the change in predicted probability "
 "when x_{t,j} is replaced by its training-window median x̄_{j}:", indent=False)
equation("a_{t,j}^{(m)} = p^{(m)}(x_t) − p^{(m)}(x_t with x_{t,j} ← x̄_{j})", 7)
para("Occlusion is model-agnostic, exact for the model being explained, and cheap enough to compute for every day of a long "
 "walk-forward test; it is closely related to the removal principle behind SHAP and removal-based benchmarks [@lundberg,hooker]. The "
 "ensemble attribution is the mean over the three models. The agent then measures *rationale agreement* between the two non-linear "
 "learners,", indent=False)
equation("κ_t = ⟨a_t^{(GBM)}, a_t^{(MLP)}⟩ / (‖a_t^{(GBM)}‖ ‖a_t^{(MLP)}‖)", 8)
para("A negative κ_t means that the two models attribute their forecasts to conflicting evidence, a situation in which the "
 "disagreement problem [@krishna] signals low epistemic reliability even if the averaged probability looks confident. Explanation "
 "quality is audited with two metrics: *faithfulness*, the ratio F of the mean absolute change in ensemble probability when the three "
 "most-attributed features are removed to the change when three random features are removed (F > 1 indicates faithful attributions "
 "[@hooker]), and *stability*, the mean Spearman rank correlation of global importance between consecutive re-training windows "
 "[@alvarez].", indent=False)
heading("3.7 Governor Agent", 2)
para("Daily index direction is only weakly predictable, so the governor is designed as a *risk overlay* rather than a market-timing "
 "rule: the portfolio is invested by default, which preserves the equity risk premium, and the other agents can only reduce exposure. "
 "The exposure is a chain of interpretable gates:", indent=False)
equation("w_{t} = h(p\u0303_{t} < 0.5 \u2212 \u03b3  \u2227  \u03ba_{t} \u2265 \u03ba_{min}) \u00b7 min(1, \u03c3^{\u2217}/\u03c3_{t}) \u00b7 h(VaR_{t} < \u2113) \u00b7 h(B_{t})", 9)
para("where h(\u00b7) equals 0.5 when its condition holds and 1 otherwise. The first factor is the explanation-agreement gate: a calibrated "
 "forecast cuts exposure only when it is confidently bearish (p\u0303_{t} below 0.5 \u2212 \u03b3) *and* the GBM and MLP rationales agree "
 "(\u03ba_{t} \u2265 \u03ba_{min} = 0); a bearish forecast whose rationales conflict is ignored. \u03c3^{\u2217} is the annualised volatility "
 "budget, \u2113 = \u22122.5% is the daily VaR limit, and B_{t} is a drawdown circuit breaker that triggers when strategy drawdown exceeds "
 "15% and stays active for 21 trading days before re-arming from the new reference level, which avoids the whipsaw of threshold-release "
 "rules. Halving rather than eliminating exposure bounds the cost of a wrong signal. The volatility budget \u03c3^{\u2217} and confidence "
 "margin \u03b3 are the only tuned parameters and are selected on a validation period that precedes the test period (Section 4.2). For "
 "every day the governor writes a decision card containing the action, the calibrated probability, VaR, rationale agreement, the three "
 "main drivers with signed attributions and every rule that changed the exposure.", indent=False)

# ================================================================== 4 EXPERIMENTAL DESIGN
heading("4. Experimental Design")
heading("4.1 Data", 2)
para("Daily closing levels of the NIFTY 50 (^NSEI) and S&P 500 (^GSPC) indices and of their implied-volatility indices (India VIX, "
 "^INDIAVIX; CBOE VIX, ^VIX) were obtained from Yahoo Finance for 2008-2025, and extended to November 2026 for the fresh hold-out of Section 5.7. NIFTY 50 represents a large emerging market with higher "
 "trading frictions, while the S&P 500 represents the most liquid developed market. Table 2 summarises the samples after feature "
 "construction. Round-trip-equivalent proportional costs of 10 bp (NIFTY 50) and 5 bp (S&P 500) per unit of turnover are charged, "
 "reflecting typical index-fund or futures execution costs in each market.", indent=False)
table("Table 2. Dataset summary",
      ["Item", "NIFTY 50", "S&P 500"],
      [["Usable sample (after features)", "{N_PERIOD}", "{S_PERIOD}"],
       ["Observations (total / validation / test / hold-out)", "{N_NOBS} / {N_NVAL} / {N_NTEST} / {N_H_N}", "{S_NOBS} / {S_NVAL} / {S_NTEST} / {S_H_N}"],
       ["Validation / test / hold-out", "2011-14 / 2015-25 / 2026", "2011-14 / 2015-25 / 2026"],
       ["Share of up days (test)", "{N_UP}", "{S_UP}"],
       ["Volatility input", "{N_VIXSRC}", "{S_VIXSRC}"],
       ["Transaction cost per unit turnover", "10 bp", "5 bp"]],
      [6.0, 5.0, 5.0])
heading("4.2 Nested Walk-Forward Protocol", 2)
para("All predictions are strictly out of sample. Starting on the first trading day of 2011, models are re-trained every 63 trading days "
 "(about one quarter) on an expanding window that contains only past data; the most recent 20% of each window is held out for "
 "probability calibration, and the subsequent 63 days are predicted with frozen models. Model hyperparameters were fixed in advance "
 "(Section 4.4). The governor's volatility budget \u03c3^{\u2217} and confidence margin \u03b3 are selected from a pre-declared grid "
 "(\u03c3^{\u2217} \u2208 {12%, 15%, 20%}, \u03b3 \u2208 {0, 0.02, 0.04}) by the Sharpe ratio on the 2011-2014 validation period only, giving "
 "\u03c3^{\u2217} = {N_SEL_TV}, \u03b3 = {N_SEL_G} for NIFTY 50 and \u03c3^{\u2217} = {S_SEL_TV}, \u03b3 = {S_SEL_G} for S&P 500. The 2015-2025 test "
 "period is then evaluated once with these settings, which guards against back-test overfitting [@lopez,baileylp].", indent=False)
heading("4.3 Baselines and Ablations", 2)
para("RA-XAgent is compared with (i) buy-and-hold (BH); (ii) a 50/200-day moving-average trend rule (SMA); (iii-v) stand-alone LR, GBM "
 "and MLP signals that are long when p > 0.5; (vi) the uncalibrated ensemble signal (ENS) without risk or explanation layers; and "
 "(vii) a volatility-targeting rule (VT), w_{t} = min(1, \u03c3^{\u2217}/\u03c3_{t}) with the same validation-selected budget, which is the "
 "strongest simple risk-management benchmark [@moreira]. The "
 "contribution of each agent is isolated by ablations that remove the risk agent (no volatility targeting, VaR gate or circuit breaker), "
 "the explanation-agreement gate, the confidence gate or the calibration step.", indent=False)
heading("4.4 Evaluation Metrics and Implementation", 2)
para("Predictive quality is measured by accuracy, AUC, F1-score, Brier score [@brier] and expected calibration error (ECE, 10 bins); "
 "economic performance by CAGR, annualised volatility, Sharpe and Sortino ratios (zero risk-free rate), maximum drawdown (MDD), Calmar "
 "ratio, daily 95% CVaR (mean of the worst 5% of daily returns) [@rockafellar] and annual turnover. Sharpe differences are tested with a "
 "one-sided circular block bootstrap (block length 20 days, 1,000 resamples) that preserves serial dependence and heavy tails "
 "[@politis,ledoit]; VaR coverage with the Kupiec test (Eq. 6); explanations with the faithfulness ratio and stability of Section 3.6. "
 "The framework is implemented in Python with scikit-learn [@sklearn]: logistic regression with C = 0.5; histogram GBM (classifier and "
 "quantile regressor) with depth 3, learning rate 0.05 and 200 iterations; an MLP with layers (32, 16), L2 penalty 10^{\u22123} and early "
 "stopping; fixed governor settings \u2113 = \u22122.5%, \u03ba_{min} = 0, a 15% drawdown trigger, 21-day cool-down and cut factor 0.5; "
 "random seed 42.", indent=False)

# ================================================================== 5 RESULTS
heading("5. Results")
heading("5.1 Predictive Performance and Calibration", 2)
models = [("LR", "Logistic regression"), ("GBM", "Gradient-boosted trees"), ("MLP", "Multilayer perceptron"),
          ("ENSCAL", "Ensemble (isotonic)")]
rows, groups = [], []
for mk, mname in (("N", "NIFTY 50"), ("S", "S&P 500")):
    groups.append(len(rows)); rows.append([mname, "", "", "", "", ""])
    for k, lab in models:
        rows.append([lab] + ["{%s_P_%s_%s}" % (mk, k, m) for m in ("ACC", "AUC", "F1", "BRIER", "ECE")])
para("Table 3 reports test-period classification results. As expected for daily index direction, skill is small: the calibrated "
 "ensemble reached accuracies of {N_P_ENSCAL_ACC} (NIFTY 50) and {S_P_ENSCAL_ACC} (S&P 500), close to the share of up days, and AUCs "
 "of {N_P_ENSCAL_AUC} and {S_P_ENSCAL_AUC}. The S&P 500 AUCs near 0.50 show almost no ranking skill, which is consistent with a highly "
 "efficient market [@fama,krauss] and is the reason why RA-XAgent uses forecasts only as a bounded overlay instead of a timing rule. "
 "Calibration matters for that use: after isotonic mapping the ECE was {N_P_ENSCAL_ECE} and {S_P_ENSCAL_ECE}, so the confidence "
 "margin of the governor is applied to probabilities that can be read as frequencies.", indent=False)
table("Table 3. Test-period predictive performance (2015-2025)",
      ["Model", "Accuracy", "AUC", "F1-score", "Brier", "ECE"], rows, [5.2, 2.2, 2.2, 2.2, 2.2, 2.0], size=8, group_rows=groups,
      note="Note: Brier score and ECE - lower is better. Daily direction is a low signal-to-noise target; small AUC gains above 0.5 can be economically relevant after risk management.")
heading("5.2 Risk-Adjusted Trading Performance", 2)
strats = [("BH", "Buy-and-hold"), ("SMA", "SMA 50/200 trend"), ("LR", "LR signal"), ("ENS", "Ensemble signal"), ("VT", "Volatility targeting"), ("RAX", "RA-XAgent (proposed)")]
cols = ("CAGR", "VOL", "SR", "SOR", "MDD", "CAL", "CVAR", "TO", "PSR")
rows, groups = [], []
for mk, mname in (("N", "NIFTY 50"), ("S", "S&P 500")):
    groups.append(len(rows)); rows.append([mname] + [""] * len(cols))
    for k, lab in strats:
        rows.append([lab] + ["{%s_T_%s_%s}" % (mk, k, c) for c in cols])
para("Table 4 and Figure 2 present the economic results net of costs. RA-XAgent's clearest effect is on downside risk: maximum drawdown "
 "fell from {N_T_BH_MDD} to {N_T_RAX_MDD} (NIFTY 50) and from {S_T_BH_MDD} to {S_T_RAX_MDD} (S&P 500), and daily CVaR from {N_T_BH_CVAR} "
 "to {N_T_RAX_CVAR} and from {S_T_BH_CVAR} to {S_T_RAX_CVAR}. Its Sharpe ratio was {N_T_RAX_SR} against {N_T_BH_SR} for buy-and-hold on "
 "NIFTY 50 and {S_T_RAX_SR} against {S_T_BH_SR} on the S&P 500 (Calmar {N_T_RAX_CAL} vs. {N_T_BH_CAL} and {S_T_RAX_CAL} vs. "
 "{S_T_BH_CAL}), with no significant Sharpe difference from buy-and-hold (p = {N_T_RAX_PSR} and {S_T_RAX_PSR}). The volatility-targeting "
 "benchmark is the decisive comparison: VT reached Sharpe ratios of {N_T_VT_SR} and {S_T_VT_SR} and drawdowns of {N_T_VT_MDD} and "
 "{S_T_VT_MDD}, so the tail protection of RA-XAgent comes largely from its volatility budget and the agents on top of it do not raise "
 "the risk-adjusted return (p = {N_T_RAX_PVT} and {S_T_RAX_PVT} for RA-XAgent over VT); on NIFTY 50, where confident bearish forecasts "
 "were more frequent, acting on them cost return. Used as timing rules, the stand-alone ML signals trade heavily (ensemble turnover "
 "{N_T_ENS_TO} and {S_T_ENS_TO} per year versus {N_T_RAX_TO} and {S_T_RAX_TO}) and mostly earn lower risk-adjusted returns than "
 "buy-and-hold.", indent=False)
table("Table 4. Test-period risk-adjusted performance net of transaction costs (2015-2025)",
      ["Strategy", "CAGR", "Vol.", "Sharpe", "Sortino", "MDD", "Calmar", "CVaR95", "Turnover", "p(ΔSR)"],
      rows, [3.3, 1.45, 1.35, 1.3, 1.35, 1.45, 1.3, 1.5, 1.7, 1.35], size=7.5, group_rows=groups,
      note="Note: Vol. = annualised volatility; MDD = maximum drawdown; CVaR95 = mean of the worst 5% of daily returns; turnover = annual sum of |Δw|; p(ΔSR) = one-sided block-bootstrap p-value for H0: SR(strategy) ≤ SR(buy-and-hold).")
figure("fig2_equity_drawdown.png", "Figure 2. Test-period growth of one unit (log scale, top) and monthly drawdown trough (bottom) for NIFTY 50 and S&P 500", 11.5)
heading("5.3 Ablation Study", 2)
abl = [("RAX", "Full RA-XAgent"), ("NORISK", "without risk agent"), ("NOXAI", "without explanation gate"),
       ("NOGATE", "without confidence gate"), ("NOCAL", "without calibration")]
rows = [[lab] + ["{%s_A_%s_%s}" % (mk, k, c) for mk in ("N", "S") for c in ("CAGR", "SR", "MDD", "P")] for k, lab in abl]
para("Table 5 isolates each agent; p is the one-sided block-bootstrap p-value that the full model has a higher Sharpe ratio than the "
 "variant. Removing the risk agent restores most of the market return (CAGR {N_A_NORISK_CAGR} and {S_A_NORISK_CAGR}) but brings "
 "drawdown back to {N_A_NORISK_MDD} and {S_A_NORISK_MDD}, so it is the source of tail protection. Removing the explanation-agreement "
 "gate lowered the Sharpe ratio from {N_A_RAX_SR} to {N_A_NOXAI_SR} on NIFTY 50 (p = {N_A_NOXAI_P}) and from {S_A_RAX_SR} to "
 "{S_A_NOXAI_SR} on the S&P 500 (p = {S_A_NOXAI_P}): bearish forecasts with conflicting rationales ({N_X_BEARVETO} and {S_X_BEARVETO} "
 "of days) were wrong often enough that ignoring them paid off, which is direct evidence that explanation agreement carries information "
 "about forecast reliability. The confidence-margin and calibration ablations have small, insignificant effects (for NIFTY 50 the "
 "selected margin is \u03b3 = 0, so that ablation coincides with the full model).", indent=False)
table("Table 5. Ablation of RA-XAgent components (test period, net of costs)",
      ["Variant", "N: CAGR", "N: Sharpe", "N: MDD", "N: p", "S: CAGR", "S: Sharpe", "S: MDD", "S: p"],
      rows, [3.6, 1.55, 1.55, 1.55, 1.55, 1.55, 1.55, 1.55, 1.55], size=7.5,
      note="Note: N = NIFTY 50; S = S&P 500; p = one-sided block-bootstrap p-value for H0: SR(full model) \u2264 SR(variant).")
para("Table 6 varies one group of governor settings at a time around the selected configuration. Drawdown stays far below "
 "buy-and-hold in every case and the Sharpe ratio moves within a narrow band; a larger volatility budget raises the NIFTY 50 Sharpe "
 "ratio at the cost of deeper drawdowns, an expected risk-return trade-off rather than a fragile optimum.")
srow = lambda lab, vals, keys: [lab, vals] + ["{%s_%s}" % (mk, k) for mk in ("N", "S") for k in keys]
rows = [srow("\u03c3^{\u2217} with \u03b3 = 0", "12 / 15 / 20%", ["SENS_12_0", "SENS_15_0", "SENS_20_0"]),
        srow("\u03c3^{\u2217} with \u03b3 = 0.02", "12 / 15 / 20%", ["SENS_12_2", "SENS_15_2", "SENS_20_2"]),
        srow("VaR limit \u2113", "\u22122.0 / \u22122.5 / \u22123.0%", ["SENSV_20", "SENSV_25", "SENSV_30"]),
        srow("Drawdown trigger", "10 / 15 / 20%", ["SENSD_10", "SENSD_15", "SENSD_20"])]
table("Table 6. Sensitivity of RA-XAgent to governor settings (test period; Sharpe / maximum drawdown)",
      ["Setting varied", "Values", "N: 1st", "N: 2nd", "N: 3rd", "S: 1st", "S: 2nd", "S: 3rd"],
      rows, [3.2, 2.3, 1.75, 1.75, 1.75, 1.75, 1.75, 1.75], size=7.5,
      note="Note: 1st/2nd/3rd refer to the values in the second column, in order; other settings are held at their validation-selected values.")
heading("5.4 Reliability of Explanations and Risk Estimates", 2)
rows = [["Faithfulness ratio F (>1 is faithful)", "{N_X_FRATIO}", "{S_X_FRATIO}"],
        ["Stability: Spearman ρ of global importance between windows", "{N_X_STAB}", "{S_X_STAB}"],
        ["Days with GBM-MLP rationales in conflict (\u03ba < 0)", "{N_X_XGATE}", "{S_X_XGATE}"],
        ["Days with confident bearish forecast", "{N_X_BEAR}", "{S_X_BEAR}"],
        ["... of which ignored by the explanation gate", "{N_X_BEARVETO}", "{S_X_BEARVETO}"],
        ["VaR95 violation rate, raw quantile model (target 5%)", "{N_X_VIOLRAW}", "{S_X_VIOLRAW}"],
        ["Kupiec POF p-value, raw quantile model", "{N_X_KUPIECRAW}", "{S_X_KUPIECRAW}"],
        ["VaR95 violation rate, conformalized (target 5%)", "{N_X_VIOL}", "{S_X_VIOL}"],
        ["Kupiec POF p-value, conformalized", "{N_X_KUPIEC}", "{S_X_KUPIEC}"]]
para("Table 7 audits the two components that make the decisions trustworthy. Removing the three most-attributed features changed the "
 "ensemble probability {N_X_FRATIO} times (NIFTY 50) and {S_X_FRATIO} times (S&P 500) as much as removing three random features, so "
 "the attributions identify the inputs that actually drive the forecasts [@hooker]. Global importance was moderately stable across "
 "re-training windows (ρ = {N_X_STAB} and {S_X_STAB}), and the most influential features (Figure 3) were {N_TOP3} for NIFTY 50 and "
 "{S_TOP3} for S&P 500, i.e. short-term reversal, volatility and overbought/oversold effects that are economically interpretable. The "
 "risk agent shows why conformalization matters: the raw quantile model had violation rates of {N_X_VIOLRAW} and {S_X_VIOLRAW} against "
 "the nominal 5% (Kupiec p = {N_X_KUPIECRAW} and {S_X_KUPIECRAW}), whereas the conformalized VaR had {N_X_VIOL} and {S_X_VIOL} "
 "(p = {N_X_KUPIEC} and {S_X_KUPIEC}), so correct unconditional coverage cannot be rejected in either market [@kupiec,romano].", indent=False)
table("Table 7. Explanation-quality and risk-model reliability diagnostics", ["Diagnostic", "NIFTY 50", "S&P 500"], rows, [9.0, 2.6, 2.6])
figure("fig3_importance.png", "Figure 3. Global feature importance (mean absolute occlusion attribution of the ensemble), 2015-2025", 11.5)
heading("5.5 Behaviour in Stress Periods", 2)
per = [("COVID", "COVID-19 crash (15 Feb - 30 Apr 2020)"), ("Y2022", "2022 tightening (Jan - Oct 2022)"),
       ("HV", "High-volatility tercile (annualised)"), ("LV", "Low-volatility tercile (annualised)")]
rows = [[lab] + ["{%s_S_%s_%s_%s}" % (mk, k, s, c) for mk in ("N", "S") for c in ("RET", "MDD") for s in ("BH", "RAX")] for k, lab in per]
para("Reliability matters most when markets are stressed. Table 8 compares buy-and-hold and RA-XAgent in two crisis windows and in the "
 "high- and low-volatility terciles of the out-of-sample period. During the COVID-19 crash, the drawdown of buy-and-hold was "
 "{N_S_COVID_BH_MDD} (NIFTY 50) and {S_S_COVID_BH_MDD} (S&P 500), against {N_S_COVID_RAX_MDD} and {S_S_COVID_RAX_MDD} for RA-XAgent. "
 "In high-volatility regimes, the volatility budget and VaR gate reduce exposure automatically, while in calm regimes the agent stays "
 "close to fully invested. Its drawdown advantage is therefore concentrated in turbulent periods (high-volatility drawdown "
 "{N_S_HV_BH_MDD} vs. {N_S_HV_RAX_MDD} and {S_S_HV_BH_MDD} vs. {S_S_HV_RAX_MDD}), at the cost of missing part of the sharp rebounds that "
 "also occur in those regimes.", indent=False)
table("Table 8. Returns and maximum drawdown in stress periods and volatility regimes",
      ["Period", "N: Ret BH", "N: Ret RAX", "N: MDD BH", "N: MDD RAX", "S: Ret BH", "S: Ret RAX", "S: MDD BH", "S: MDD RAX"],
      rows, [4.4, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45, 1.45], size=7.5,
      note="Note: Ret = cumulative return in crisis windows and annualised mean return in volatility terciles; terciles are based on the volatility-index level.")
heading("5.6 Decision Cards", 2)
para("Table 9 shows one decision card per market, taken verbatim from the audit log for the day with the most extreme "
 "predicted VaR. Each card states what the system did, the evidence behind it and which safeguards were "
 "triggered, in a form that an analyst, compliance officer or auditor can check against the stored model outputs.", indent=False)
rows = [["NIFTY 50, {N_CARD_1_DATE}", "{N_CARD_1}"], ["S&P 500, {S_CARD_1_DATE}", "{S_CARD_1}"]]
table("Table 9. Examples of decision cards generated by the governor agent", ["Market, date", "Decision card"], rows, [3.4, 12.6], size=7.5, left_cols=(0, 1))

heading("5.7 Fresh Hold-Out: January-November 2026", 2)
para("As a final check independent of every design decision, the frozen framework was run on data that became available only after "
 "the study was designed: all 2026 trading days up to {N_H_END} for NIFTY 50 ({N_H_N} days) and {S_H_END} for the S&P 500 ({S_H_N} "
 "days). In this calm period (Table 10) the overlay gave up return relative to buy-and-hold (Sharpe {N_H_RAX_SR} vs. {N_H_BH_SR} and "
 "{S_H_RAX_SR} vs. {S_H_BH_SR}), cut drawdown on the S&P 500 ({S_H_BH_MDD} to {S_H_RAX_MDD}) but not on NIFTY 50 ({N_H_BH_MDD} vs. "
 "{N_H_RAX_MDD}), and lowered CVaR in both markets. The conformal VaR kept valid coverage (Kupiec p = {N_H_KUPIEC} and {S_H_KUPIEC}) "
 "and the explanation gate again helped (Sharpe {N_H_RAX_SR} vs. {N_H_NOXAI_SR} and {S_H_RAX_SR} vs. {S_H_NOXAI_SR}); eleven months "
 "are too short for significance tests, so this is supporting evidence only.", indent=False)
hs = [("BH", "Buy-and-hold"), ("VT", "Volatility targeting"), ("NOXAI", "RA-XAgent without explanation gate"), ("RAX", "RA-XAgent (proposed)")]
rows = [[lab] + ["{%s_H_%s_%s}" % (mk, k, c) for mk in ("N", "S") for c in ("RET", "SR", "MDD", "CVAR")] for k, lab in hs]
table("Table 10. Fresh hold-out results, January-November 2026 (frozen design, net of costs)",
      ["Strategy", "N: Return", "N: Sharpe", "N: MDD", "N: CVaR95", "S: Return", "S: Sharpe", "S: MDD", "S: CVaR95"],
      rows, [4.0, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5], size=7.5,
      note="Note: Return = cumulative return over the hold-out; Sharpe annualised; N = NIFTY 50; S = S&P 500.")

# ================================================================== 6 DISCUSSION
heading("6. Discussion")
para("*Explanation as a control signal.* In RA-XAgent explanations act on the decision instead of describing it afterwards. "
 "Disagreement between the rationales of a tree ensemble and a neural network, usually treated as a nuisance [@krishna], is read as a "
 "symptom of epistemic uncertainty hidden by the averaged probability; because the gate only halves exposure its cost is bounded, and "
 "the ablation in Table 5 and the 2026 hold-out show that it has measurable economic value. *Risk control as a performability "
 "property.* The value of the design lies in bounded tails, validated risk estimates and traceable actions rather than in better point "
 "forecasts, consistent with volatility-management evidence [@moreira] and the low signal-to-noise ratio of daily prediction "
 "[@fama,sezer]; the deterministic decision cards also support the record keeping and human oversight required for high-risk AI "
 "[@euact], unlike generated LLM rationales [@tradingagents,finmem].", indent=False)
para("*Limitations.* Only two indices, a long-only overlay and daily data are studied, and governor settings were tuned on a short "
 "validation period with a small grid. The forecasting agent has little stand-alone skill; RA-XAgent did not outperform plain "
 "volatility targeting on the Sharpe ratio, was below buy-and-hold on NIFTY 50 and lagged buy-and-hold in the calm 2026 hold-out, so "
 "it suits risk-constrained and regulated users rather than return-maximising investors. Occlusion attributions depend on the "
 "reference value and ignore interactions, and p-values over several strategies should be read with the caution recommended for "
 "back-tests [@harvey,baileylp].")

# ================================================================== 7 CONCLUSION
heading("7. Conclusion")
para("This paper presented RA-XAgent, an explainable and risk-aware agentic framework in which perception, forecasting, risk, "
 "explanation and governor agents jointly produce a bounded, calibrated and auditable daily exposure. Explanation agreement between "
 "heterogeneous learners is used as a decision gate, and risk is enforced through validated, transparent rules inside the decision loop. "
 "On NIFTY 50 and S&P 500 over 2015-2025, maximum drawdown fell from {N_T_BH_MDD} and {S_T_BH_MDD} to {N_T_RAX_MDD} and {S_T_RAX_MDD}, "
 "conformal VaR coverage was valid, explanations were faithful (F = {N_X_FRATIO} and {S_X_FRATIO}), and the explanation-agreement gate "
 "gave a statistically supported benefit that persisted in a fresh 2026 hold-out, at a visible return cost in calm markets. Future work "
 "will extend the framework to multi-asset portfolios, learn governor thresholds with constrained reinforcement learning and study "
 "human-in-the-loop use of the decision cards. Data (Yahoo Finance) and code that reproduce every table and figure are "
 "available at https://github.com/NawnitRP/RA-XAgent.", indent=False)

# ================================================================== DECLARATIONS
heading("Declarations")
para("*Conflict of interest.* The authors declare that they have no conflict of interest.", indent=False)
para("*Funding.* This research received no specific grant from any funding agency in the public, commercial or not-for-profit sectors.", indent=False)
para("*Data and code availability.* The data are publicly available from Yahoo Finance; the code and results that reproduce every table and "
 "figure are available at https://github.com/NawnitRP/RA-XAgent.", indent=False)
heading("Acknowledgements")
para("The authors received no financial support for the research, authorship and/or publication of this article.", indent=False)

# ================================================================== REFERENCES
heading("References")
used = set(ORDER)
for i, k in enumerate(ORDER, 1):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format; pf.left_indent, pf.first_line_indent, pf.space_after = Cm(0.63), Cm(-0.63), Pt(1)
    pf.tab_stops.add_tab_stop(Cm(0.63))
    r = p.add_run(f"{i}.\t"); r.font.size = Pt(8)
    add_runs(p, REFS[k].replace("[", "(").replace("]", ")"), size=8)

doc.save(OUT)
unused = set(REFS) - used
print(f"Saved {OUT}. References cited: {len(ORDER)}; uncited: {sorted(unused) or 'none'}")
print(f"Result placeholders still empty: {len(MISSING)}" + (" (run agentic_fin.py first)" if MISSING else ""))
# claim checks for sentences whose direction is stated in words
if R:
    def num(k): return float(R[k].strip("%"))
    warn = []
    sv = lambda k: float(R[k].split(" / ")[1].strip("%"))
    for m in ("N", "S"):
        if num(f"{m}_T_RAX_MDD") >= num(f"{m}_T_BH_MDD"): warn.append(f"{m}: MDD not reduced")
        if num(f"{m}_S_COVID_RAX_MDD") >= num(f"{m}_S_COVID_BH_MDD"): warn.append(f"{m}: COVID MDD not reduced")
        if abs(num(f"{m}_T_RAX_CVAR")) >= abs(num(f"{m}_T_BH_CVAR")): warn.append(f"{m}: CVaR not reduced")
        if num(f"{m}_X_FRATIO") <= 1: warn.append(f"{m}: faithfulness ratio <= 1")
        if num(f"{m}_X_KUPIEC") < 0.05: warn.append(f"{m}: conformal VaR rejected by Kupiec")
        if abs(num(f"{m}_X_VIOLRAW") - 5) <= abs(num(f"{m}_X_VIOL") - 5): warn.append(f"{m}: conformal not closer to 5%")
        if num(f"{m}_A_NOXAI_SR") >= num(f"{m}_A_RAX_SR"): warn.append(f"{m}: XAI-gate ablation does not lower Sharpe")
        if num(f"{m}_T_RAX_PSR") <= 0.05: warn.append(f"{m}: Sharpe significantly above BH - strengthen wording")
        if num(f"{m}_T_RAX_PVT") <= 0.05: warn.append(f"{m}: RAX significantly beats VT - text says it does not")
        for k in ("NOGATE", "NOCAL"):
            if R[f"{m}_A_{k}_P"] != "-" and num(f"{m}_A_{k}_P") <= 0.05: warn.append(f"{m}: {k} ablation significant")
        if any(sv(k) >= num(f"{m}_T_BH_MDD") for k in R if k.startswith(f"{m}_SENS")): warn.append(f"{m}: some sensitivity MDD >= BH")
    if num("N_T_RAX_SR") >= num("N_T_BH_SR"): warn.append("N: Sharpe not below BH (limitations say below)")
    for m in ("N", "S"):
        if num(f"{m}_H_RAX_SR") >= num(f"{m}_H_BH_SR"): warn.append(f"{m}: hold-out Sharpe not below BH (text says gave up return)")
        if abs(num(f"{m}_H_RAX_CVAR")) >= abs(num(f"{m}_H_BH_CVAR")): warn.append(f"{m}: hold-out CVaR not lowered")
        if num(f"{m}_H_KUPIEC") < 0.05: warn.append(f"{m}: hold-out VaR rejected")
        if num(f"{m}_H_RAX_SR") <= num(f"{m}_H_NOXAI_SR"): warn.append(f"{m}: hold-out XAI gate did not help")
    if num("S_H_RAX_MDD") >= num("S_H_BH_MDD") or num("N_H_RAX_MDD") < num("N_H_BH_MDD"): warn.append("hold-out MDD wording wrong")
    if num("N_X_BEAR") <= num("S_X_BEAR"): warn.append("bearish forecasts not more frequent on NIFTY")
    print("CLAIM CHECK: " + ("all worded claims consistent with results" if not warn else "; ".join(warn)))
