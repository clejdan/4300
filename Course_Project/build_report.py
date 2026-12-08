"""Builds Final_Report.docx (IEEE-style, two columns) from the notebook outputs in results/ and figures/.

Run from the Course_Project folder:  python build_report.py
Requires python-docx (pip install python-docx). All numbers in tables are read from results/*.csv;
numbers quoted in the prose were checked against the notebook output (see results/ and final_project.ipynb).
"""
import re, os, sys
import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

OUT = sys.argv[1] if len(sys.argv) > 1 else "Final_Report.docx"
FONT = "Times New Roman"

# ----------------------------------------------------------------------------- references (IEEE)
REFS = {
    "ball": 'M. Ball et al., "Total delay impact study: A comprehensive assessment of the costs and impacts of '
            'flight delay in the United States," NEXTOR, Univ. of California, Berkeley, CA, USA, Oct. 2010.',
    "bts": 'Bureau of Transportation Statistics, "Reporting Carrier On-Time Performance (1987-present)," '
           'U.S. Dept. of Transportation, TranStats. [Online]. Available: https://www.transtats.bts.gov '
           '(accessed Dec. 2026).',
    "kim": 'Y. J. Kim, S. Choi, S. Briceno, and D. Mavris, "A deep learning approach to flight delay prediction," '
           'in Proc. IEEE/AIAA 35th Digital Avionics Systems Conf. (DASC), 2016, pp. 1-6.',
    "emb": 'C. Guo and F. Berkhahn, "Entity embeddings of categorical variables," arXiv:1604.06737, 2016.',
    "roll": 'V. Cerqueira, L. Torgo, and I. Mozetic, "Evaluating time series forecasting models: An empirical study '
            'on performance estimation methods," Mach. Learn., vol. 109, pp. 1997-2028, 2020.',
    "sk": 'F. Pedregosa et al., "Scikit-learn: Machine learning in Python," J. Mach. Learn. Res., vol. 12, '
          'pp. 2825-2830, 2011.',
    "torch": 'A. Paszke et al., "PyTorch: An imperative style, high-performance deep learning library," in Proc. '
             'Adv. Neural Inf. Process. Syst. (NeurIPS), 2019, pp. 8024-8035.',
    "adam": 'D. P. Kingma and J. Ba, "Adam: A method for stochastic optimization," in Proc. Int. Conf. Learn. '
            'Represent. (ICLR), 2015.',
    "pr": 'J. Davis and M. Goadrich, "The relationship between precision-recall and ROC curves," in Proc. 23rd Int. '
          'Conf. Mach. Learn. (ICML), 2006, pp. 233-240.',
    "pandas": 'W. McKinney, "Data structures for statistical computing in Python," in Proc. 9th Python in Science '
              'Conf. (SciPy), 2010, pp. 56-61.',
}
cite_order = []

def cite_text(keys):
    nums = []
    for k in keys:
        if k not in cite_order: cite_order.append(k)
        nums.append(cite_order.index(k) + 1)
    return ", ".join(f"[{n}]" for n in nums)

# ----------------------------------------------------------------------------- document plumbing
doc = Document()
st = doc.styles["Normal"]
st.font.name = FONT; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

def set_cols(section, num, space_pt=18):
    sp = section._sectPr
    cols = sp.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols"); sp.append(cols)
    cols.set(qn("w:num"), str(num)); cols.set(qn("w:space"), str(int(space_pt * 20)))

def page_setup(section):
    section.page_width, section.page_height = Inches(8.5), Inches(11)
    section.top_margin, section.bottom_margin = Pt(54), Pt(72)
    section.left_margin = section.right_margin = Pt(44.65)
    section.header_distance = section.footer_distance = Pt(36)

TOKEN = re.compile(r"(\*\*.+?\*\*|\*.+?\*|\[@[^\]]+\])")
def add_runs(p, text, size=10, bold=False, italic=False, smallcaps=False):
    for part in TOKEN.split(text):
        if not part: continue
        b, i = bold, italic
        if part.startswith("[@"):
            part = cite_text([k.strip().lstrip("@") for k in part[1:-1].split(",")])
        elif part.startswith("**"): part, b = part[2:-2], True
        elif part.startswith("*"): part, i = part[1:-1], True
        r = p.add_run(part); r.font.name = FONT; r.font.size = Pt(size); r.bold = b; r.italic = i
        r.font.small_caps = smallcaps
        r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

def fmt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, indent=0.0, exact=12, keep_next=False, left=0.0, hang=0.0):
    pf = p.paragraph_format
    p.alignment = align
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.first_line_indent = Inches(indent) if not hang else Inches(-hang)
    pf.left_indent = Inches(left + hang)
    if exact: pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(exact)
    pf.keep_with_next = keep_next
    pf.widow_control = True

def para(text, **kw):
    p = doc.add_paragraph(); add_runs(p, text); fmt(p, indent=kw.pop("indent", 0.17), **kw); return p

def h1(text):
    p = doc.add_paragraph(); add_runs(p, text.upper(), size=10, smallcaps=False)
    fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=8, after=4, keep_next=True); return p

def h2(text):
    p = doc.add_paragraph(); add_runs(p, text, size=10, italic=True)
    fmt(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2, keep_next=True); return p

def figure(path, caption, width=3.4):
    p = doc.add_paragraph(); p.add_run().add_picture(path, width=Inches(width))
    fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=4, after=2, exact=0, keep_next=True)
    c = doc.add_paragraph(); add_runs(c, caption, size=8)
    fmt(c, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, exact=9.5)

def cell_borders(cell, **kw):
    tcPr = cell._tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for edge, val in kw.items():
        e = OxmlElement(f"w:{edge}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(val)); e.set(qn("w:color"), "000000")
        b.append(e)
    tcPr.append(b)

def table(caption, header, rows, widths, size=7.5, bold_rows=()):
    c = doc.add_paragraph(); add_runs(c, caption, size=8)
    fmt(c, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=3, exact=9.5, keep_next=True)
    t = doc.add_table(rows=1 + len(rows), cols=len(header)); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    mar = OxmlElement("w:tblCellMar")
    for side in ("left", "right"):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), "40"); e.set(qn("w:type"), "dxa"); mar.append(e)
    look = t._tbl.tblPr.find(qn("w:tblLook"))
    (look.addprevious(mar) if look is not None else t._tbl.tblPr.append(mar))
    for ri, row in enumerate([header] + rows):
        for ci, val in enumerate(row):
            cell = t.cell(ri, ci); cell.width = Inches(widths[ci])
            p = cell.paragraphs[0]
            add_runs(p, str(val), size=size, bold=(ri == 0 or ri - 1 in bold_rows))
            fmt(p, align=WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER, exact=0, keep_next=True)
            kw = {}
            if ri == 0: kw = dict(top=8, bottom=4)
            if ri == len(rows): kw = dict(bottom=8)
            if kw: cell_borders(cell, **kw)
    sp = doc.add_paragraph(); fmt(sp, exact=4, after=2); return t

def add_page_number(section):
    p = section.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(); r.font.size = Pt(9); r.font.name = FONT
    for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tag)
        else:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
        r._r.append(e)

# ----------------------------------------------------------------------------- data from the notebook outputs
t1 = pd.read_csv("results/table1_data_summary.csv", index_col=0)
t2 = pd.read_csv("results/table2_method_comparison.csv", index_col=0)
g_lr = pd.read_csv("results/grid_lr.csv")
g_mlp = pd.read_csv("results/grid_mlp.csv")
cases = pd.read_csv("results/cases_of_interest.csv")
g3 = pd.read_csv("results/table3_group_metrics.csv")
t4 = pd.read_csv("results/table4_topk_lift.csv")
runs = pd.read_csv("results/all_runs.csv")

# ----------------------------------------------------------------------------- title block (one column)
sec0 = doc.sections[0]; page_setup(sec0); add_page_number(sec0); set_cols(sec0, 1)
p = doc.add_paragraph(); add_runs(p, "Predicting Flight Arrival Delays Before Departure: Logistic Regression versus an "
                                     "Embedding Neural Network on BTS On-Time Data", size=20)
fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=8, exact=24)
for line, sz, b in [("Clejah Nathello Daniel", 11, False), ("[Department of Computer Science]", 9, False),
                    ("[University / Institution]", 9, False), ("[City, State] · [email address]", 9, False)]:
    p = doc.add_paragraph(); add_runs(p, line, size=sz, bold=b); fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, exact=12)
p = doc.add_paragraph(); fmt(p, exact=6, after=2)

# ----------------------------------------------------------------------------- body (two columns)
sec1 = doc.add_section(WD_SECTION.CONTINUOUS); set_cols(sec1, 2, 18)

p = doc.add_paragraph()
add_runs(p, "*Abstract*—", size=9, bold=True)
add_runs(p, "Flight delays impose large costs on passengers and airlines, yet most delay causes are not known until "
            "shortly before departure. We ask how much of a flight’s 15-minute arrival delay can be predicted from "
            "schedule and route information alone. Using Bureau of Transportation Statistics on-time data for "
            "January–March 2025 (1.61 million completed domestic flights), we compare a PyTorch logistic regression "
            "baseline with a neural network that learns embeddings for departure hour, day of week, carrier, origin and "
            "destination. Models are always trained on earlier months and scored on a later one, with encoders, "
            "thresholds and hyperparameters fit without the test month. On held-out March, all models rank late flights "
            "better than chance (ROC AUC 0.62–0.63 versus 0.50), but the embedding network does not improve on "
            "logistic regression (0.628 versus 0.623) and does not beat a three-feature baseline (0.629). Precision at "
            "the chosen threshold is only 0.23 against a 0.20 delay rate. Schedule information carries weak signal; "
            "weather and inbound-aircraft status are the likely missing pieces.", size=9, bold=True)
fmt(p, indent=0.0, exact=10.5, after=4)
p = doc.add_paragraph()
add_runs(p, "*Index Terms*—", size=9, bold=True)
add_runs(p, "flight delay prediction, logistic regression, neural networks, categorical embeddings, class imbalance, "
            "temporal validation", size=9, bold=True)
fmt(p, indent=0.0, exact=10.5, after=4)

# ---- I. Introduction
h1("I. Introduction")
para("Late flights cost passengers time and airlines money; one comprehensive U.S. study put the annual total at roughly "
     "$33 billion for 2007 [@ball]. In the first quarter of 2025, about one in five completed domestic flights in our data "
     "arrived 15 or more minutes late, the threshold the U.S. Department of Transportation uses to call a flight delayed. "
     "A model that flags likely delays before departure could help airlines position crews and aircraft and could help "
     "travelers choose among itineraries, but only if its predictions are honest about how much they can be trusted.")
para("The objective of this project is to predict, from information available before a flight departs, whether it will "
     "arrive 15 or more minutes late, and to test whether a more flexible model improves on a simple baseline. The data come "
     "from the Bureau of Transportation Statistics (BTS) Reporting Carrier On-Time Performance database [@bts]. Prior work "
     "has applied deep learning to flight delay prediction [@kim], and learned embeddings are a standard way to give neural "
     "networks high-cardinality categorical inputs such as airport codes [@emb]. We ask whether such embeddings help when "
     "only schedule and route facts are allowed as predictors.")
para("Delay prediction is usually framed in one of two ways. Airport-level or network-level models forecast how delayed "
     "a region will be from recent system state, and flight-level models classify or regress the delay of a single "
     "scheduled flight. Flight-level work often draws on weather, aircraft rotation and traffic-flow data in addition to "
     "schedule fields [@kim]. Those richer inputs are not part of the public BTS table, and an honest question for a "
     "student-scale project is how far the schedule fields alone go. A second methodological issue is evaluation: because "
     "flights are ordered in time and delay conditions drift, random train/test splits overstate performance, and "
     "forecast-style rolling-origin evaluation is the safer design [@roll]. We adopt it here.")
para("Our contributions are: (1) a leakage-safe, time-ordered comparison of a logistic regression baseline and an "
     "embedding neural network under one shared evaluation plan; (2) evidence, with run-to-run variation, that the "
     "added flexibility gives no meaningful gain on these predictors; and (3) diagnostics, including weekly performance "
     "and individual cases, showing where and why the models fail.")

para("In brief, we find that (i) schedule and route information gives weak but real ranking skill, with ROC AUC about "
     "0.63 on a later held-out month against 0.50 for chance; (ii) a neural network with learned embeddings does not "
     "improve on logistic regression or on a three-feature baseline overall, though it is somewhat better among the "
     "top 1% of scored flights; and (iii) the models flag very different shares of flights for different carriers and "
     "are not calibrated, which limits how the scores can responsibly be used. Section II describes the data, Section "
     "III the methods, Section IV the results and Section V their interpretation.")
# ---- II. Data
h1("II. Data")
h2("A. Source, unit of observation and period")
para("The data are the BTS Reporting Carrier On-Time Performance files [@bts], which airlines report to the Department of "
     "Transportation. One row is one scheduled domestic U.S. flight on one date. We use the 15 columns listed in the "
     "project README and the months January, February and March 2025: 539,747, 504,884 and 600,872 rows, "
     "respectively, for 1,645,503 rows in total.")
h2("B. Sample construction")
para("Cancelled flights (30,640) and diverted flights (3,817) have no arrival delay and are excluded, as are 15 exact "
     "duplicate rows (probably real same-day flights on the same route and time, removed for simplicity; 0.001% of rows). "
     "This leaves 1,611,031 flights across 14 carriers and 333 origin airports (Table I). After this step no column has "
     "missing values, so no imputation was needed. Implausible values were checked in Checkpoint 1 (negative scheduled "
     "time or non-positive distance) and none were found.")
tab1_rows = []
for idx, r in t1.iterrows():
    mo = {"1": "Jan", "2": "Feb", "3": "Mar", "All": "All"}.get(str(idx), str(idx))
    tab1_rows.append([mo, f"{int(r.Flights):,}", f"{r.Delay_rate*100:.1f}%", int(r.Carriers), int(r.Airports), f"{r.Mean_distance:.0f}"])
table("TABLE I. DATA SUMMARY AFTER EXCLUSIONS (COMPLETED FLIGHTS)",
      ["Month", "Flights", "Late 15+", "Carriers", "Airports", "Mean mi"], tab1_rows, [0.5, 0.75, 0.6, 0.6, 0.6, 0.6],
      bold_rows=(len(tab1_rows) - 1,))
h2("C. Outcome and predictors")
para("The outcome is ARR\\_DEL15, equal to 1 if the flight arrived 15 or more minutes after its scheduled arrival time "
     "and 0 otherwise; 19.7% of flights are late, so classes are imbalanced. Predictors are limited to facts known "
     "before departure: scheduled departure hour (derived from the scheduled departure time), day of week, carrier, "
     "origin, destination, scheduled elapsed time and distance. The outcome, the cancelled and diverted flags and the "
     "flight date are never predictors, and month is not used because test months never appear in training.".replace("\\_", "_"))
table("TABLE II. PREDICTORS AND EXCLUDED COLUMNS",
      ["Variable", "Type", "Role", "Known before departure?"],
      [["DEP_HOUR", "categorical (0–23)", "predictor (derived from CRS_DEP_TIME)", "yes, scheduled"],
       ["DAY_OF_WEEK", "categorical (1–7)", "predictor", "yes"],
       ["OP_UNIQUE_CARRIER", "categorical (14)", "predictor", "yes"],
       ["ORIGIN, DEST", "categorical (333)", "predictors", "yes"],
       ["CRS_ELAPSED_TIME", "numeric (min)", "predictor, standardized", "yes, scheduled"],
       ["DISTANCE", "numeric (mi)", "predictor, standardized", "yes"],
       ["ARR_DEL15", "binary", "outcome", "no"],
       ["CANCELLED, DIVERTED", "binary", "used only to filter rows", "no"],
       ["FL_DATE / MONTH", "date", "used only to split by time", "yes, but not a predictor"]],
      [1.0, 0.8, 0.95, 0.75], size=6.5)
h2("D. Limitations")
para("Only three winter months are covered, so summer thunderstorms and holiday peaks are absent. Excluding cancelled "
     "flights removes some of the worst-disrupted days, which makes the remaining sample look more benign than the "
     "full operation. The data contain no weather, no air-traffic conditions and no information on where the aircraft "
     "came from, which are the usual causes of delay. Finally, delay rates move from month to month (18.8%, 20.8%, "
     "19.6%) and within months, so any model faces a shifting target.")
h2("E. Changes since Checkpoint 1")
para("Checkpoint 1 and 2 used January 2025 only (539,747 rows) with a single split inside the month (train January 1–21, "
     "test January 22–31), where the delay rate fell from 23.3% to 13.5% and validation AUC (0.625) overstated test AUC "
     "(0.548). We therefore moved to multiple months with month-level splits. We planned to cover more of 2025, but the "
     "analysis here uses January–March; the code reads every monthly file found in the data folder, so more months can be "
     "added without changes. Other changes: the date is built from year, month and day columns, month is no longer a "
     "predictor, and an alternative model, a second baseline comparison and run-to-run variation were added.")

h2("F. Temporal variation of the outcome")
para("The delay rate is not constant over time. By month it is 18.8%, 20.8% and 19.6% (Table I), and inside March the "
     "weekly rate runs from 14.6% to 30.9% (Fig. 6). This matters for evaluation in two ways: a model fitted to past "
     "months can misjudge the base rate of a future month, and a decision threshold chosen on one month (here February, "
     "20.8% late) is applied to another (March, 19.6%). It is the main reason we evaluate forward in time.")
# ---- III. Methods
h1("III. Methods")
h2("A. Evaluation design and leakage control")
para("We use rolling-origin evaluation [@roll]: for a test month, models train on all earlier months. The month just before "
     "the test month serves as validation for choosing the decision threshold, using a model trained on the months "
     "before it. With three months the only test fold is March (train January–February, 1,018,745 flights; test "
     "592,286 flights). Notebook assertions verify that training dates precede validation dates, which precede test "
     "dates, and that no forbidden column is a predictor. Scalers, encoders and category vocabularies are fit on "
     "training data only.")
para("We use month-level time splits rather than a random split of flights because a random split would put flights "
     "from the same day, with the same weather and congestion, in both training and test data, rewarding a model for "
     "memorizing day-specific conditions it will not have for future flights. The month-level design is stricter, so "
     "scores are probably lower than a random split would show; we did not run a random-split comparison.")
h2("B. Preprocessing and features")
para("The only engineered feature is departure hour, the first two digits of the scheduled departure time. Scheduled "
     "elapsed time and distance are standardized. For logistic regression, departure hour, day of week, carrier, origin and "
     "destination are one-hot encoded (scikit-learn [@sk]); categories with fewer than 100 training flights, and any "
     "unseen category, share one “infrequent” bucket. Hour is categorical because delay rate is not linear in "
     "hour (Fig. 1). For the neural network the same five variables become integer indices with the same rare-category "
     "rule; data handling used pandas [@pandas].")
h2("C. Models")
para("*Benchmark.* Always predict on time. *Simple baseline.* Logistic regression on hour, day of week and distance, the "
     "patterns seen in our Checkpoint 1 EDA. *Full baseline.* The same model on all seven predictors. Both are a single "
     "linear layer in PyTorch [@torch] producing a logit, trained with binary cross-entropy "
     "(BCEWithLogitsLoss), the Adam optimizer [@adam], mini-batches of 4,096 and a positive-class weight equal to the "
     "on-time-to-late ratio in the training data (about 4.06) so that missing a late flight costs more than a false alarm. "
     "The full model has 619 parameters. A side effect of the class weight is that scores are shifted upward, so they rank "
     "flights well but are not calibrated probabilities (Section IV-D).")
para("*Alternative model.* An embedding neural network. Each categorical variable gets a learned embedding vector "
     "(dimension min(16, ⌈n/2⌉) for n categories), which is concatenated with the two standardized numeric "
     "predictors and passed through two hidden layers (64 and 32 units, ReLU, dropout 0.1) to a single logit. The "
     "five embedding tables have 23, 8, 15, 285 and 287 entries (hour, day, carrier, origin, destination, each including "
     "one shared entry for rare or unseen values) and dimensions 12, 4, 8, 16 and 16, giving 15,469 parameters in all, "
     "about 25 times the logistic regression. It uses the same loss, class weight, optimizer, splits and metrics as the "
     "baselines, so the model is the only difference.")
h2("D. Hyperparameters")
para("To keep every test month out of tuning, all settings were chosen on the earliest split (train January, validate "
     "February) by validation ROC AUC. For logistic regression we tried learning rate {0.001, 0.01} and weight decay "
     "{0, 0.0001} for 5 epochs; the best was 0.01 and 0 (validation AUC 0.602; the four settings span 0.596–0.602). "
     "For the network we tried hidden width {64, 128}, dropout {0.1, 0.3} and learning rate {0.001, 0.003} for up to eight "
     "epochs and kept the best epoch; all eight settings fall between 0.601 and 0.603, and the chosen one (64, 0.1, 0.003, "
     "two epochs) is not meaningfully better than the rest (Table III; full grids in Appendix Tables A1–A2).")
table("TABLE III. HYPERPARAMETER SEARCH (VALIDATION: FEBRUARY)",
      ["Item", "Searched", "Chosen", "Val. AUC"],
      [["Logistic regression", "learning rate {0.001, 0.01}; weight decay {0, 1e-4}; 5 epochs", "0.01; 0; 5 epochs", "0.596\u20130.602"],
       ["Embedding NN", "hidden {64, 128}; dropout {0.1, 0.3}; learning rate {0.001, 0.003}; up to 8 epochs", "64; 0.1; 0.003; 2 epochs", "0.601\u20130.603"],
       ["Fixed for both", "batch size, optimizer, class weight, seed", "4,096; Adam; 4.06; 42", "\u2014"],
       ["Decision threshold", "0.05\u20130.95, step 0.01, maximizing F1 on the validation month", "0.41\u20130.44", "\u2014"]],
      [0.75, 1.5, 0.8, 0.45], size=6.5)
h2("E. Evaluation metrics")
para("Because only about one flight in five is late, accuracy is misleading (always predicting on time scores 0.80). "
     "We therefore report ROC AUC and PR AUC first: they measure how well a model ranks late flights above on-time ones "
     "without a cutoff, and PR AUC is compared with the no-skill value equal to the delay rate [@pr]. Precision, "
     "recall and F1 follow, at the threshold that maximizes F1 on the validation month; accuracy is last. Models are "
     "retrained with three random seeds (0, 1, 2) on the test fold and we report mean ± standard deviation. "
     "Because a warning system would act on only the highest-risk flights, we also report precision among the top 1%, 5%, "
     "10% and 20% of flights by score, as a multiple of the base rate (lift). Finally, we audit performance by carrier, "
     "origin-airport size, distance and departure time: ROC AUC within each group and the share of the group’s flights that "
     "the model flags as late.")
h2("F. Software, compute and reproducibility")
para("All experiments ran on a personal computer (Apple M3 CPU, 16 GB memory, no GPU, 4 PyTorch threads) with "
     "Python 3.13, PyTorch 2.13.0, scikit-learn 1.9.0 and pandas 3.0.3. The notebook final_project.ipynb reproduces every "
     "table and figure from the monthly CSV files; seeds are fixed (42 for tuning, 0\u20132 for the reported runs) and paths "
     "are relative. The README lists packages, the BTS download steps and run instructions. The repository holds no "
     "credentials and does not include the large raw data files.")
h2("G. Data handling and privacy")
para("The BTS table is public, aggregate flight-level data and contains no passenger or crew information. We use only "
     "the fields in Table II, and the analysis does not attempt to identify individual aircraft, crews or travelers.")

# ---- IV. Results
h1("IV. Results")
h2("A. Exploratory analysis")
para("Delay risk depends strongly on when a flight is scheduled. The share of late arrivals rises from about 11% for "
     "5 a.m. departures to about 26% for 7–8 p.m. departures, and falls again late at night (Fig. 1). The pattern "
     "repeats in all three months. By day of week, Sunday (24.0%) and Monday (22.3%) are the worst and Tuesday (14.8%) "
     "is the best (Fig. 2). Distance matters little: the late share is 19.2%, 20.1% and 20.3% for flights under 500, "
     "500–999 and 1,000–1,999 miles and 17.6% beyond 2,000 miles. Hour and day are therefore the patterns "
     "a simple baseline can use; whether carrier and airport identity add more is what the full models test.")
figure("figures/rep_fig1_hour.png", "Fig. 1. Share of flights arriving 15+ minutes late by scheduled departure hour, one "
       "line per month. Delay risk climbs through the day in every month; the jagged early-morning values come from few flights.")
figure("figures/rep_fig7_dow_dist.png", "Fig. 2. Share of flights arriving 15+ minutes late by day of week (left) and by "
       "scheduled distance (right), January–March 2025.")
para("Carriers differ more than distance does (Fig. 3). Over the three months the late share runs from 16.0% for Hawaiian "
     "and 16.5% for Southwest to 25.4% for Frontier and 28.7% for regional carrier OH, against 19.7% overall, "
     "and busy origins range from about 12% (Oakland, San Jose) to 25\u201327% (Palm Beach, Washington National) among the 65 "
     "origins with at least 5,000 flights. These raw differences mix carrier behavior with where and when each carrier "
     "flies, so they are associations, not causes, but they are the reason carrier and airport identity are candidate "
     "predictors.")
figure("figures/rep_fig8_carrier.png", "Fig. 3. Share of flights arriving 15+ minutes late by carrier, January\u2013March 2025 "
       "(dashed line: overall 19.7%). Carriers range from 16% to 29%.")
h2("B. Method comparison")
para("Table IV compares the models on the held-out March fold under the same evaluation plan. All three models rank "
     "late flights better than chance. The embedding network (ROC AUC 0.628 ± 0.003, PR AUC 0.279 ± 0.003) is "
     "slightly ahead of the full logistic regression (0.623, 0.270), but the gaps, about 0.005 and 0.009, are small next to "
     "the run-to-run spread, and the simple three-feature logistic regression is as good on ROC AUC (0.629). Adding "
     "carrier and airport identity did not give a reliable gain in ranking.")
rows2 = []
for name, r in t2.iterrows():
    rows2.append([name.replace(" (hour, day, distance)", "").replace(" (all predictors)", "").replace("Embedding neural net", "Embedding NN")] +
                 [str(r[c]).replace(" ± ", "\n±") for c in ["Accuracy", "Precision", "Recall", "F1", "ROC AUC", "PR AUC"]])
table("TABLE IV. TEST-MONTH RESULTS (MARCH 2025, MEAN±SD OVER 3 SEEDS)",
      ["Model", "Acc.", "Prec.", "Recall", "F1", "ROC AUC", "PR AUC"], rows2, [0.8, 0.45, 0.45, 0.45, 0.45, 0.45, 0.45], size=6.5)
para("The three-way comparison isolates three questions. Against the benchmark, every model shows real ranking skill "
     "(ROC AUC 0.62\u20130.63 against 0.50). Between the simple and full logistic regressions, which differ only by "
     "carrier, origin, destination and scheduled elapsed time, there is no gain (0.629 versus 0.623); the full model has "
     "more than 600 one-hot features learned from two months, and some of them are probably noise, though we did not test "
     "that. Between the full logistic regression and the network, which see identical inputs, the difference is the model "
     "class, and the network is only 0.005 ahead in ROC AUC.")
para("Fig. 4 shows the same story as curves: the three ROC curves nearly overlap and sit modestly above the diagonal. At "
     "the validation-chosen thresholds (0.41–0.44, below 0.5 because of the class weight) the models call most "
     "flights late (Fig. 5): recall is 0.79–0.86 but precision is only 0.23–0.24 against a 0.196 delay rate, so "
     "about 3.3 false alarms accompany each correct late warning and accuracy (0.40–0.46) is far below the 0.804 "
     "of the benchmark. The benchmark has the best accuracy but is useless as a warning, which is why accuracy is "
     "reported last.")
figure("figures/rep_fig2_roc_pr.png", "Fig. 4. ROC (left) and precision-recall (right) curves on March 2025 for seed 0 (ROC AUC "
       "0.627, 0.622 and 0.625; Table IV gives three-seed means). Dashed lines are no-skill references.")
figure("figures/rep_fig4_confusion.png", "Fig. 5. Confusion matrices on March 2025 at the validation-chosen threshold. Both models "
       "catch most late flights but raise many false alarms.")
h2("C. Variation across seeds, folds and weeks")
seed_rows = []
last_fold = runs.fold.max()
for kind, nm in [("simple_lr", "Simple LR"), ("full_lr", "Full LR"), ("mlp", "Embedding NN")]:
    d = runs[(runs.fold == last_fold) & (runs.model == kind)].sort_values("seed")
    seed_rows.append([nm] + [f"{v:.4f}" for v in d["ROC AUC"]] + [f"{d['ROC AUC'].mean():.4f}±{d['ROC AUC'].std():.4f}"])
table("TABLE V. TEST ROC AUC BY RANDOM SEED (MARCH 2025)", ["Model", "Seed 0", "Seed 1", "Seed 2", "Mean±SD"],
      seed_rows, [0.9, 0.6, 0.6, 0.6, 0.8])
para("Seed-to-seed standard deviations are 0.001–0.003 in ROC AUC (Table V), so the ranking among the three models is "
     "within noise. Seeds only capture training randomness, not the choice of test window. With three months of data "
     "there is a single test fold, so we cannot report a fold-to-fold standard deviation; instead Fig. 6 splits March "
     "into weeks. Weekly ROC AUC ranges from 0.56 to 0.70 and moves with the delay rate (14.6% to 30.9%); the two "
     "highest-AUC weeks are also the two with the highest delay rates, though the last “week” has only three days. "
     "This suggests schedule patterns are easier to see on disrupted days, and that the single-month result would shift "
     "with a different test window by much more than the seed noise does.")
figure("figures/rep_fig3_weekly.png", "Fig. 6. Weekly ROC AUC for each model in March 2025 (lines) and the weekly delay rate "
       "(grey bars). Week 5 covers March 29–31 only.")
h2("D. Top-ranked flights and calibration")
para("A warning system would act only on the flights it is surest about, so we also measure precision among the "
     "highest-scored flights (Table VI). The embedding network is best at the very top: among its top 1% of flights (about "
     "5,900), 40.7% were late, 2.1 times the base rate, against 37.1% (1.9x) for the full logistic regression and 23.8% "
     "(1.2x) for the simple one. This is the one place where the extra capacity shows a visible advantage, and it fits the "
     "idea that embeddings isolate specific high-risk carrier and route combinations that the linear models cannot; "
     "it is a single seed, and by the top 20% the three models are indistinguishable (1.5x).")
topk_rows = [[r["Top share flagged"], r["Simple LR"], r["Full LR"], r["Embedding NN"]] for _, r in t4.iterrows()]
table("TABLE VI. PRECISION (LIFT) AMONG THE TOP-SCORED FLIGHTS, MARCH 2025",
      ["Top share", "Simple LR", "Full LR", "Embedding NN"], topk_rows, [0.7, 0.9, 0.9, 0.9])
para("Fig. 7 shows that the scores rise steadily with the observed late share, so the ordering is informative, but they "
     "are not probabilities: the class weight pushes the mean score to 0.49 while the observed late rate is 0.196, and "
     "the lowest decile of scores (mean 0.26) corresponds to 8% late flights. Scores must be recalibrated, for example "
     "on the validation month, before being read as chances of delay.")
figure("figures/rep_fig6_calibration.png", "Fig. 7. Observed late share against mean score by score decile (March 2025). The curves are "
       "monotone but far from the diagonal because of the class weight.")
h2("E. Performance by group")
sel = [("Carrier", g) for g in g3[g3["Group type"] == "Carrier"]["Group"]] + [("Origin size", g) for g in
       ["Large hub (top 10 origins)", "Mid-size (rank 11-50)", "Small (rank 51+)"]] + \
      [("Departure hour", g) for g in ["00-05h", "06-11h", "12-17h", "18-23h"]]
def group_rows(df, pairs=None):
    out = []
    for _, r in df.iterrows():
        if pairs is not None and (r["Group type"], r["Group"]) not in pairs: continue
        nm = r["Group"].replace("Large hub (top 10 origins)", "Top-10 hubs").replace("Mid-size (rank 11-50)", "Rank 11–50").replace("Small (rank 51+)", "Rank 51+")
        nm = ("Carrier " + nm) if r["Group type"] == "Carrier" else nm
        out.append([nm, f"{r.Flights/1000:.0f}k", f"{r['Late %']:.1f}", f"{r['AUC full LR']:.3f}", f"{r['AUC NN']:.3f}",
                    f"{r['Flagged % (NN)']:.0f}", f"{r['Precision (NN)']:.3f}"])
    return out
hdr = ["Group", "Flights", "Late %", "AUC LR", "AUC NN", "Flagged %", "Prec. NN"]
table("TABLE VII. PERFORMANCE BY GROUP, MARCH 2025 (FLAGGED = PREDICTED LATE BY THE NETWORK)", hdr,
      group_rows(g3, set(sel)), [1.0, 0.45, 0.45, 0.45, 0.45, 0.5, 0.5], size=6.5)
para("Pooled results hide differences across groups (Table VII; the full table is in the Appendix). Ranking quality is "
     "similar for large hubs, mid-size and small origin airports (network AUC 0.61–0.63), but the share of flights "
     "flagged as late varies widely by carrier, from 43% of Carrier HA flights to 97% of Carrier OH flights, and "
     "precision ranges from 0.17 to 0.27 across all 14 carriers. Within time-of-day blocks the AUC falls to "
     "0.58–0.60 from 0.625 overall, so much of the ranking skill comes from the hour pattern itself; the "
     "network flags 35% of 00–05h flights but 88% of evening flights, matching base rates of 8.7% and 26.4%.")
h2("F. Cases of interest")
c = {r.case: r for r in cases.itertuples()}
k1 = c["NN: most confident correct late flight"]; k2 = c["NN: most confident false alarm"]
k3 = c["NN: most confident miss"]; k4 = [v for k, v in c.items() if k.startswith("Largest disagreement")][0]
para(f"The most confident correct warning ({k1.OP_UNIQUE_CARRIER} {k1.ORIGIN}–{k1.DEST}, {k1.FL_DATE}, "
     f"scheduled at hour {int(k1.DEP_HOUR)}, {k1.DISTANCE:.0f} mi; network score {k1.P_NN:.2f}) and the most confident "
     f"false alarm ({k2.OP_UNIQUE_CARRIER} {k2.ORIGIN}–{k2.DEST}, {k2.FL_DATE}) are the same carrier, route and hour one week "
     f"apart. The model gives them identical scores because their inputs are identical; the data cannot say why one was "
     f"late and the other was not. The most confident miss is a short Hawaiian hop ({k3.OP_UNIQUE_CARRIER} {k3.ORIGIN}–{k3.DEST}, "
     f"{k3.FL_DATE}, hour {int(k3.DEP_HOUR)}, {k3.DISTANCE:.0f} mi) that the network scored {k3.P_NN:.2f} but arrived late; "
     f"early-morning flights are usually on time, and the cause is not in the predictors. Finally, a late flight on "
     f"{k4.FL_DATE} ({k4.OP_UNIQUE_CARRIER} {k4.ORIGIN}–{k4.DEST}, hour {int(k4.DEP_HOUR)}) is where the models "
     f"disagree most: the network scored it {k4.P_NN:.2f} against {k4.P_LR:.2f} for logistic regression, probably through the origin "
     f"and carrier embeddings, though we did not verify the reason.")

# ---- V. Discussion
h1("V. Discussion and Conclusions")
h2("A. What the results mean")
para("In the original problem context the answer is sobering: schedule and route facts alone separate late from on-time "
     "flights only weakly. An AUC near 0.63 means a randomly chosen late flight gets a higher score than a randomly chosen "
     "on-time flight about 63% of the time, and within a time-of-day block it is closer to 59%. The alternative model "
     "did not help on the headline metrics. The embedding network matched but did not beat a three-feature logistic "
     "regression, which suggests the main limit is the information in the inputs, not model capacity: what drives a given "
     "delay (weather, an inbound aircraft arriving late, air-traffic programs) is not in these columns. The one benefit "
     "we saw is at the extreme top of the ranking (Table VI), where learned embeddings find some route-and-carrier "
     "combinations that are reliably late, but that rests on one seed and a small slice of flights. The improvement over "
     "Checkpoint 2 (test AUC 0.548 to about 0.63) should not be credited to modeling: the test window, training size and "
     "month-to-month shift all changed.")
h2("B. Appropriate and inappropriate uses")
para("The model is suitable for coarse planning, such as knowing that evening and Sunday–Monday flights are riskier, "
     "for flagging a short list of highest-risk flights for closer monitoring, and as a baseline for richer models. It "
     "should not be used to advise an individual traveler: at the F1 threshold about 3.3 false alarms accompany each "
     "correct alert, and even among the top 1% of flights about 1.5 of every 2.5 alerts are wrong. It should not be used "
     "to judge or rank carriers or airports, to set prices or to make decisions that affect someone’s pay or service, "
     "and its scores should not be read as probabilities (Fig. 7).")
h2("C. Data and modeling limitations")
para("Three winter months and a single test fold limit how far the conclusions generalize; the threshold, chosen on "
     "February (20.8% late), sits on a different base rate than March (19.6%), and weekly AUC swings from 0.56 to 0.70. "
     "The binary outcome hides delay length, and removing cancelled and diverted flights removes the most disrupted "
     "cases. Hyperparameters were tuned on one split, and the model differences are small relative to what a single split "
     "can resolve. The seeds quantify training randomness only; with 592,286 test flights, sampling error in AUC is "
     "small, so the dominant uncertainty is how the result changes with time, which more months would measure. Finally, "
     "predictors that describe the route are not independent across rows: the same flights recur daily, which makes "
     "effective sample size smaller than the row count.")
h2("D. Fairness and ethical concerns")
para("Carrier and airport identity are predictors, so the model can learn that certain carriers or smaller airports "
     "are “late,” which may reflect network structure and congestion more than anything the carrier or community "
     "controls. Our group audit (Table VII) shows this is not hypothetical: the network flags 97% of one regional "
     "carrier’s flights but 43% of another carrier’s, so identical-looking on-time flights face different false-alarm "
     "rates depending on who operates them, and precision at small airports (0.21) is lower than at the largest hubs (0.24). "
     "Used for pricing, rankings or reputation, such scores could unfairly burden small communities or carriers. We did "
     "not test fairness-constrained thresholds; per-group thresholds or dropping carrier identity are options to study. "
     "The data are public, aggregate flight records and contain no passenger information.")
h2("E. Practical next step")
para("The most promising next step is to add information that exists at departure time and is likely to matter: the "
     "inbound aircraft’s previous-leg delay (BTS tail-number data) and hourly weather at origin and destination. "
     "These should be evaluated on a full year with time-ordered folds, including summer, and compared with a "
     "gradient-boosted tree baseline. Before any operational use, scores should be recalibrated on a recent month and "
     "checked group by group.")
h2("F. Lessons and what we would do differently")
para("Three lessons stand out. First, the evaluation design changed the story: the Checkpoint 2 validation AUC (0.625) "
     "overstated its test AUC (0.548) because the delay rate drifted inside one month, which is why we moved to "
     "month-level splits. Second, using a class weight made the scores easy to threshold for recall but unsuitable as "
     "probabilities; with hindsight we would train unweighted and choose the threshold on validation data, or "
     "recalibrate afterwards. Third, group-level checks should be routine, because the pooled metrics (AUC 0.63) gave "
     "no hint that flag rates differ so much by carrier. If repeating the project we would also spend effort on "
     "obtaining information about weather and the inbound aircraft before investing in more complex models.")
h2("G. Conclusions")
para("Using only schedule and route information, a logistic regression and an embedding neural network both predict "
     "arrival delays better than chance but weakly (ROC AUC about 0.63 on held-out March 2025), and the neural network does "
     "not improve on the simpler model except possibly among the very highest-risk flights. The evaluation was "
     "leakage-safe and time-ordered, and the main lesson is that the missing information, not the model, is the "
     "bottleneck.")

# ---- References
h1("References")
# placeholder: references are inserted after the body has been scanned for citation numbers (see bottom)
ref_anchor = doc.add_paragraph(); fmt(ref_anchor, exact=1)

# ---- Appendix
h1("Appendix")
h2("A. Hyperparameter grids")
rows_a1 = [[f"{r.lr:g}", f"{r.weight_decay:g}", int(r.best_epoch), f"{r.val_AUC:.4f}"] for r in g_lr.itertuples()]
table("TABLE A1. LOGISTIC REGRESSION GRID (VALIDATION: FEBRUARY)", ["Learning rate", "Weight decay", "Best epoch", "Val. AUC"],
      rows_a1, [0.9, 0.9, 0.8, 0.8])
rows_a2 = [[int(r.hidden), f"{r.dropout:g}", f"{r.lr:g}", int(r.best_epoch), f"{r.val_AUC:.4f}"] for r in g_mlp.itertuples()]
table("TABLE A2. EMBEDDING NETWORK GRID (VALIDATION: FEBRUARY; WEIGHT DECAY 1e-5)",
      ["Hidden", "Dropout", "Learning rate", "Best epoch", "Val. AUC"], rows_a2, [0.6, 0.6, 0.9, 0.8, 0.8])
table("TABLE A3. FULL GROUP PERFORMANCE, MARCH 2025 (FLAGGED = PREDICTED LATE BY THE NETWORK)", hdr,
      group_rows(g3), [1.0, 0.45, 0.45, 0.45, 0.45, 0.5, 0.5], size=6.5)
h2("B. Largest logistic regression coefficients")
figure("figures/rep_fig5_coef.png", "Fig. A1. Largest coefficients of the full logistic regression. Positive means more likely late. "
       "These describe associations in three winter months, not causes.")
h2("C. Contribution statement")
para("This was an individual project. Clejah Nathello Daniel carried out all data collection, analysis, modeling and writing.")
h2("D. Use of AI tools")
para("Claude Code was used to help write the analysis notebook, the report-generation script and the draft text, and "
     "to retrieve data files. The author is responsible for the content and should verify the numbers and references "
     "against the notebook output and sources.")

# ---- resolve references (numbered in order of first citation)
from docx.text.paragraph import Paragraph
anchor_el = ref_anchor._p
for n, key in enumerate(cite_order, start=1):
    new_p = OxmlElement("w:p"); anchor_el.addprevious(new_p)
    para_obj = Paragraph(new_p, ref_anchor._parent)
    add_runs(para_obj, f"[{n}]\t{REFS[key]}", size=8)
    fmt(para_obj, align=WD_ALIGN_PARAGRAPH.JUSTIFY, exact=9.5, after=2, hang=0.3)
anchor_el.getparent().remove(anchor_el)

doc.save(OUT)
print("saved", OUT, "| citations:", cite_order)
