"""Build the IDRA capstone report (DOCX -> PDF) from results.json, figures and code.

Usage:  python report/build_report.py [toc_pages.json]
Edit the STUDENT block below (name, enrollment number) and re-run, or edit the DOCX in Word.
"""
import json, re, sys, copy
from pathlib import Path
from docx import Document
from docx.shared import Pt, Inches, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml

ROOT = Path(__file__).resolve().parent.parent
R = json.load(open(ROOT / "outputs" / "results.json"))
TOC_PAGES = json.load(open(sys.argv[1])) if len(sys.argv) > 1 else {}

# ---------------------------------------------------------------- STUDENT DETAILS (edit here) ----------
STUDENT = {"name": "Supratim", "institute": "Brainware University", "roll": "BWU/BTA/23/093",
           "enrollment": "IDRA-[Enrollment Number]"}
TITLE = ("PREDICTIVE ANALYTICS FOR AIR QUALITY: A MACHINE LEARNING AND STATISTICAL INVESTIGATION "
         "OF THE DAILY AIR QUALITY INDEX IN FIVE INDIAN CITIES (2015–2024)")

doc = Document(ROOT / "report" / "template.docx")
body = doc.element.body
kids = list(body)

# ----------------------------------------------------------------------------------- cover page ------
def set_par_text(p, text, highlight=False):
    runs = p.runs
    for r in runs[1:]:
        r._element.getparent().remove(r._element)
    for br in runs[0]._element.findall(qn("w:br")):
        runs[0]._element.remove(br)
    runs[0].text = text
    if highlight:
        runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW

P = doc.paragraphs
set_par_text(P[0], TITLE)
set_par_text(P[4], f"Name: {STUDENT['name']}")
set_par_text(P[5], f"Institute: {STUDENT['institute']}")
set_par_text(P[6], f"Institute Roll No.: {STUDENT['roll']}")
set_par_text(P[7], f"Enrollment No.: {STUDENT['enrollment']}", highlight="[" in STUDENT["enrollment"])
for el in kids[16:-1]:            # remove everything after the cover-page section break
    body.remove(el)

# ------------------------------------------------------------------------------------ helpers --------
FIG = {"n": 0}; TAB = {"n": 0}
TABLE_KEYS = ["summary", "dict", "cleaning", "desc", "corr", "tests", "feat", "hyper", "reg", "clf", "clfrep", "robust", "ablation", "pc",
              "outliers", "citystat", "bp", "imp"]
TN = {k: i + 1 for i, k in enumerate(TABLE_KEYS)}
FIG_KEYS = ["aqi", "pollutants", "city", "scatter", "heat", "time", "bucket", "audit", "models", "pred", "cm", "perm", "pc", "cityyear"]
FN_ = {k: i + 1 for i, k in enumerate(FIG_KEYS)}
HEADINGS = []                     # (level, text) for TOC

def fmt(x, d=2):
    s = f"{x:.{d}f}"
    return s.lstrip("-") if float(s) == 0 else s
def pct(x, d=1): return f"{100 * x:.{d}f}%"
def num(x):      return f"{int(round(x)):,}"

def add_runs(p, text, size=None, italic=False, bold=False, color=None):
    """Mini markup: **bold**, *italic*, `code`."""
    for tok in re.split(r"(\*\*.+?\*\*|`.+?`|\*.+?\*)", text):
        if not tok:
            continue
        b, i, c = bold, italic, False
        if tok.startswith("**"): tok, b = tok[2:-2], True
        elif tok.startswith("`"): tok, c = tok[1:-1], True
        elif tok.startswith("*") and len(tok) > 2: tok, i = tok[1:-1], True
        r = p.add_run(tok); r.bold = b or None; r.italic = i or None
        if c:
            r.font.name = "Courier New"; r._element.rPr.rFonts.set(qn("w:cs"), "Courier New"); r.font.size = Pt((size or 11) - 1)
        elif size:
            r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color)

def para(text="", align="justify", size=None, after=None, before=None, keep=False, italic=False, bold=False, style="Normal", left=None):
    p = doc.add_paragraph(style=style)
    add_runs(p, text, size=size, italic=italic, bold=bold)
    pf = p.paragraph_format
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
    if after is not None: pf.space_after = Pt(after)
    if before is not None: pf.space_before = Pt(before)
    if keep: pf.keep_with_next = True
    if left is not None: pf.left_indent = Inches(left)
    return p

def h1(text, page_break=False):
    p = doc.add_paragraph(style="Heading 1")
    if page_break: p.paragraph_format.page_break_before = True
    r = p.add_run(text); r.font.name = "Times New Roman"; r._element.rPr.rFonts.set(qn("w:cs"), "Times New Roman")
    HEADINGS.append((1, text)); return p

def h2(text):
    p = doc.add_paragraph(style="Heading 2"); p.add_run(text); HEADINGS.append((2, text)); return p

def bullets(items, size=None):
    for t in items:
        p = doc.add_paragraph(style="List Bullet"); add_runs(p, t, size=size); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(3)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(8)

def numbered(items, label_fmt="{}."):
    for i, t in enumerate(items, 1):
        p = doc.add_paragraph(style="Normal"); pf = p.paragraph_format
        pf.left_indent = Inches(0.35); pf.first_line_indent = Inches(-0.35); pf.space_after = Pt(5)
        pf.tab_stops.add_tab_stop(Inches(0.35))
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_runs(p, label_fmt.format(i) + "\t" + t)

def caption(text):
    p = doc.add_paragraph(style="Caption"); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(text); p.paragraph_format.space_after = Pt(10); return p

def cell_borders(tc, color="808080", sz=6):
    tcPr = tc.get_or_add_tcPr(); b = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz)); e.set(qn("w:space"), "0"); e.set(qn("w:color"), color); b.append(e)
    tcPr.append(b)

def shade(tc, fill):
    tcPr = tc.get_or_add_tcPr(); s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill); tcPr.append(s)

def table(key, header, rows, widths, caption_text, align=None, size=9.5, bold_rows=(), first_col_bold=False):
    """widths in inches; align per column: 'l','c','r'."""
    TAB["n"] += 1
    assert TN[key] == TAB["n"], (key, TAB["n"])
    t = doc.add_table(rows=1 + len(rows), cols=len(header)); t.style = doc.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    tblPr = t._tbl.tblPr
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    align = align or ["l"] * len(header)
    amap = {"l": WD_ALIGN_PARAGRAPH.LEFT, "c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT}
    for ri, row in enumerate([header] + rows):
        tr = t.rows[ri]; trPr = tr._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); trPr.append(cs)
        if ri == 0:
            th = OxmlElement("w:tblHeader"); trPr.append(th)
        for ci, val in enumerate(row):
            c = tr.cells[ci]; c.width = Inches(widths[ci]); c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell_borders(c._tc)
            if ri == 0: shade(c._tc, "EDEDED")
            p = c.paragraphs[0]; p.alignment = amap[align[ci] if ri else ("c" if align[ci] != "l" else "l")]
            pf = p.paragraph_format; pf.space_after = Pt(1); pf.space_before = Pt(1)
            add_runs(p, str(val), size=size, bold=(ri == 0) or (ri - 1 in bold_rows) or (first_col_bold and ci == 0))
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    if len(rows) <= 24:                       # keep small tables (and their caption) on one page
        for tr in t.rows:
            for c in tr.cells:
                for pp in c.paragraphs: pp.paragraph_format.keep_with_next = True
    p = caption(f"Table {TAB['n']}. {caption_text}")
    # keep the caption glued to the table's last row and add breathing room before it
    return TAB["n"]

def figure(key, fname, width, caption_text):
    FIG["n"] += 1
    assert FN_[key] == FIG["n"], (key, FIG["n"])
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(ROOT / "figures" / fname), width=Inches(width))
    caption(f"Figure {FIG['n']}. {caption_text}")
    return FIG["n"]

def code_box(text, size=8):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); t._tbl.tblPr.append(lay)
    c = t.rows[0].cells[0]; c.width = Inches(6.57); cell_borders(c._tc, "B7B7B7"); shade(c._tc, "F2F2F2")
    lines = text.strip("\n").split("\n")
    first = True
    for ln in lines:
        p = c.paragraphs[0] if first else c.add_paragraph(); first = False
        p.style = doc.styles["Code"]; r = p.add_run(ln.rstrip() if ln.strip() else " ")
        r.font.size = Pt(size); r.font.name = "Courier New"; r._element.rPr.rFonts.set(qn("w:cs"), "Courier New")
        p.paragraph_format.widow_control = False
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def spacer(pts=4):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(pts); p.paragraph_format.space_before = Pt(0)
    for r in p.runs: r.font.size = Pt(2)

def page_break():
    doc.add_page_break()

# code snippets pulled straight from the analysis script so the report and repository never disagree ----
SRC = (ROOT / "src" / "capstone_analysis.py").read_text(encoding="utf8")
def cell_code(*ids):
    out = []
    for cid in ids:
        m = re.search(rf"^# %% id={cid}\n(.*?)(?=^# %%|\Z)", SRC, flags=re.S | re.M)
        out.append(m.group(1).strip("\n"))
    return "\n\n".join(out)

# ----------------------------------------------------------------------- numbers used repeatedly ------
import pandas as pd
CLEAN = pd.read_csv(ROOT / "data" / "cleaned_city_day.csv")
D, MR, CLS, PC = R["desc"], R["model_results"], R["cls"], R["pc"]
FN = R["final_name"]; T = R["final_test"]; BOOT = R["boot"]; PERM = R["perm"]; CON = R["consistency"]
ROB = {r["Validation design"]: r for r in R["robustness"]}
rob_time = ROB["Chronological: train 2015-2022, test 2023-2024"]; rob_grp = ROB["Unseen cities (leave-one-city-out)"]
ABL = {a["Feature group"]: a for a in R["ablation"]}
POLL = ["PM2.5", "PM10", "NO", "NO2", "NOx", "NH3", "CO", "SO2", "O3", "Benzene", "Toluene", "Xylene"]
NICEP = {"PM2.5": "PM2.5", "PM10": "PM10", "NO": "NO", "NO2": "NO₂", "NOx": "NOₓ", "NH3": "NH₃", "CO": "CO", "SO2": "SO₂", "O3": "O₃",
         "Benzene": "Benzene", "Toluene": "Toluene", "Xylene": "Xylene"}
UNIT = {"PM2.5": "µg/m³", "PM10": "µg/m³", "NO": "µg/m³", "NO2": "µg/m³", "NOx": "ppb", "NH3": "µg/m³", "CO": "mg/m³", "SO2": "µg/m³",
        "O3": "µg/m³", "Benzene": "µg/m³", "Toluene": "µg/m³", "Xylene": "µg/m³"}
tests = R["tests"]
TT = {t["Test"]: t for t in tests}
t_city, t_year, t_month, t_season, t_bucket, t_chi_city, t_chi_band, t_wkend, t_viol, t_lag = tests
bmeans = CLEAN.groupby("AQI_Bucket")["AQI"].mean()
n_uniform = sum(1 for c in POLL + ["AQI"] if R["ks"][c]["p"] > 0.05)
base = MR["Baseline (mean)"]; unp = MR["Random Forest (unpruned)"]
pcm = PC["models"]; pc_best = PC["best"]
def ptxt(p): return "p < 0.001" if p < 0.001 else f"p = {p:.3f}"
def rr(x, d=4): return f"{x:.{d}f}"
max_test_r2 = max(MR[m]["Test R2"] for m in MR if m != "Baseline (mean)")
imp = R["importance"]
def cs(c): return R["cor_tbl"][c]

# ======================================================================================================
# FRONT MATTER
# ======================================================================================================
h1("DECLARATION")
para("I, " + STUDENT["name"] + ", hereby declare that the project report titled “Predictive Analytics for Air Quality: A Machine Learning and Statistical "
     "Investigation of the Daily Air Quality Index in Five Indian Cities (2015–2024)”, submitted in fulfilment of the requirements for the "
     "award of the Internship of the Summer Training Program by India Data Research Academy (IDRA), presents my own work. The analysis, "
     "code and interpretation described in this report were carried out for the purpose of this capstone project, and all external "
     "sources of data, methods and literature have been duly acknowledged in the References section.")
para("Name: " + STUDENT["name"] + "          Roll No.: " + STUDENT["roll"] + "          Signature: ____________________", align="left", before=14)

h1("ACKNOWLEDGEMENT")
para("I express my sincere gratitude to India Data Research Academy (IDRA) for the Data Science and AI training program and for the "
     "opportunity to complete this capstone project. I am deeply thankful to my supervisor, Dr. Shaheena Salam, for her guidance and "
     "feedback throughout the program, and to the IDRA instructors and learning-platform team for the study material, project guide, "
     "report template and datasets. I also thank " + STUDENT["institute"] + " for its academic support, and my family and peers for "
     "their encouragement. Finally, I acknowledge the open-source community behind Python, pandas, NumPy, SciPy, scikit-learn, "
     "Matplotlib and seaborn, without which this work would not have been possible.")

page_break()
h1("ABSTRACT")
para(f"The Air Quality Index (AQI) summarises many pollutant measurements in one number used to warn the public. This project investigates whether the "
     f"daily AQI can be predicted with machine learning from same-day pollutant concentrations, city, calendar information and past AQI values. The dataset "
     f"holds {num(R['raw_rows'])} daily records for {R['n_cities']} Indian cities (1 January 2015 – 31 December 2024) with twelve pollutants, the AQI and an AQI "
     f"category. The data were complete and free of duplicates, but a consistency audit found that PM2.5 exceeds PM10 in {pct(CON['PM2.5 greater than PM10'])} of records "
     f"and that the supplied category agrees with the band implied by the AQI in only {pct(1 - CON['AQI_Bucket differs from CPCB band of AQI'])} of records. Exploratory and statistical analysis "
     f"showed that all variables are uniformly distributed and mutually independent, that the AQI is unrelated to every pollutant (|r| ≤ {fmt(max(abs(cs(c)['Pearson r']) for c in POLL), 3)}; no "
     f"correlation is significant after Bonferroni correction), and that it does not differ between cities, years, seasons or weekdays or show autocorrelation. Seven regression models were "
     f"trained and tuned with cross-validation; the best test R² was {fmt(max_test_r2, 4)} and the selected {FN} model reached R² = {fmt(T['R2'], 4)} (RMSE {fmt(T['RMSE'], 1)} against "
     f"{fmt(base['Test RMSE'], 1)} for the mean), while a deep forest fitted its training data (R² = {fmt(unp['Train R2'], 2)}) but failed on test data. Classification of the AQI category "
     f"reached {pct(CLS['accuracy'])} accuracy against {pct(1 / 6)} expected by chance, and a permutation test confirmed the absence of signal (p = {fmt(PERM['p'], 2)}). "
     f"As a positive control, the same pipeline recovered an AQI computed from the pollutants with the CPCB method with R² = {fmt(pcm[pc_best]['Test R2'], 4)}, showing that the null "
     f"result reflects the data and not the method. The supplied AQI is therefore not predictable from the supplied variables, and the recommendations focus on data validation and on "
     f"computing the AQI with the official rule.")
para("**Keywords:** air quality index; regression; permutation test; data quality; CPCB", align="left")

page_break()
h1("TABLE OF CONTENTS")
TOC_ANCHOR = para("", after=0)

# ======================================================================================================
# 1 INTRODUCTION
# ======================================================================================================
h1("1. INTRODUCTION", page_break=True)
h2("1.1 Background")
para("Air pollution is a major public-health problem in India, where several of the world’s most polluted cities are located. Particulate matter (PM2.5 and PM10), nitrogen oxides "
     "(NO, NO₂, NOₓ), ammonia (NH₃), carbon monoxide (CO), sulphur dioxide (SO₂), ozone (O₃) and volatile organic compounds such as benzene, toluene and xylene are linked to respiratory "
     "and cardiovascular disease (Kampa & Castanas, 2008; Landrigan et al., 2018; WHO, 2021). To communicate this risk simply, the Central Pollution Control Board (CPCB) of India defines a "
     "National Air Quality Index (NAQI): each pollutant’s concentration is converted to a sub-index, the reported AQI is the highest sub-index, and the value is grouped into six categories "
     "from “Good” (0–50) and “Satisfactory” (51–100) to “Very Poor” (301–400) and “Severe” (401–500) (CPCB, 2014).")
para("Because the AQI is calculated from pollutant measurements, it is natural to ask whether machine-learning models can predict it, and whether calendar or location information helps. "
     "A model that does so reliably could fill gaps in monitoring records, provide early warnings and show which pollutants deserve attention. Such a model is only useful, however, if "
     "the data actually contain the relationship being learned—an assumption this project tests explicitly rather than takes for granted.")
h2("1.2 Context of the Problem")
para("Stakeholders include pollution-control boards that run monitoring stations, city administrations and health departments that issue advisories, researchers who combine multi-city "
     "records, and citizens who plan their day around the AQI. In practice, records are often incomplete, sensors report raw concentrations without an index, and analysts must trust data "
     "supplied by other agencies. Analytical work therefore has two duties: to build predictive models where the data support them, and to detect when the data do not.")
h2("1.3 Scope of the Study")
para(f"The study analyses one supplied dataset of {num(R['raw_rows'])} daily observations from {R['n_cities']} cities (Bangalore, Chennai, Delhi, Kolkata and Mumbai) covering ten years. It follows the complete "
     f"data-science workflow: problem definition, data understanding, cleaning, preprocessing, exploratory analysis, statistical testing, feature engineering, supervised regression and "
     f"classification, evaluation, significance testing, findings and recommendations. It does **not** cover forecasting with external weather or emission data, source apportionment, "
     f"health-outcome modelling, or validation against independent measurements from real monitoring stations.")

h1("2. PROBLEM STATEMENT AND MOTIVATION")
para("**Problem statement.** *Can the daily Air Quality Index of five Indian cities be predicted from same-day pollutant concentrations, city, calendar information and previous "
     "AQI values, and which of these variables actually carry predictive information?*")
para("The question matters for three reasons. First, an accurate model would let agencies estimate the AQI when it is missing and screen readings for errors. Second, identifying "
     "the informative variables tells network operators where measurement effort is worthwhile. Third, and most importantly for good practice, a rigorous workflow must be able to "
     "report honestly when a target is *not* predictable: publishing a model that scores well by accident, or that memorises noise, would mislead decision-makers. The project "
     "therefore combines model building with statistical tests, permutation tests and a positive control that check whether the results are real.")

h1("3. OBJECTIVES")
numbered([
    f"To audit and prepare the {num(R['raw_rows'])}-record dataset, documenting every quality and consistency issue and each cleaning decision.",
    "To describe the data and test statistically which variables, cities, years, seasons and other groups are associated with the AQI.",
    "To build, tune and compare regression models for the AQI (and classification models for the AQI category) using cross-validation for model selection.",
    "To evaluate the models on unseen data with MAE, MSE, RMSE, R², accuracy, F1 and ROC-AUC, and to test whether the results differ from chance using bootstrap and permutation tests.",
    "To validate the modelling pipeline with a positive control and to translate the findings into practical recommendations for data quality and AQI estimation.",
])

h1("4. RESEARCH QUESTIONS")
numbered([
    "What are the main characteristics and data-quality or consistency problems of the dataset?",
    "Which pollutants and other variables are associated with the AQI, and does the AQI differ by city, year, season or weekday?",
    "Does the AQI show temporal structure such as trend, seasonality or day-to-day persistence?",
    "How accurately can regression and classification models predict the AQI and the AQI category on unseen data compared with naïve baselines?",
    "If the models fail, is the cause the modelling method or the data—and what does this imply for how the dataset should be used?",
])

# ======================================================================================================
# 5 DATASET
# ======================================================================================================
h1("5. DATASET DESCRIPTION AND DATA UNDERSTANDING")
h2("5.1 Data Source")
para("The analysis uses the city-day air-quality dataset `P_8_city_day.csv`, the file designated for this project in the IDRA capstone study material (LMS). It is a single "
     "comma-separated table used for educational purposes; no personal data are involved. The file does not state units, an originating monitoring network or a licence. Units "
     "were therefore assumed to follow CPCB conventions: µg/m³ for particulates and gases, mg/m³ for CO and ppb for NOₓ. The assumption does not affect the analysis because every "
     "variable is standardised before modelling.")
h2("5.2 Dataset Size and Structure")
para(f"The dataset has **{num(R['raw_rows'])} rows and {R['raw_cols']} columns**. Each of the {R['n_cities']} cities has exactly {num(R['records_per_city'])} consecutive daily records "
     f"({R['t_start']} to {R['t_end']}), so the panel is balanced (Table {TN['summary']}). The regression target is `AQI`; the classification target is `AQI_Bucket`. "
     f"The twelve pollutant columns, the city and the date form the candidate predictors.")
table("summary", ["Characteristic", "Value", "Comment"], [
    ["Records (rows)", num(R["raw_rows"]), f"{R['n_cities']} cities × {num(R['records_per_city'])} days"],
    ["Columns", str(R["raw_cols"]), "1 date, 1 city, 12 pollutants, AQI, AQI_Bucket"],
    ["Cities", ", ".join(R["cities"]), "Balanced panel"],
    ["Period and frequency", f"{R['t_start']} → {R['t_end']}", "Daily; no gaps in any city"],
    ["Targets", "AQI; AQI_Bucket", f"AQI range {D['AQI']['Min']:.1f}–{D['AQI']['Max']:.1f}; six categories"],
    ["Missing cells / duplicates", f"{R['missing_cells']} / {R['dup_rows']}", "Complete and unique records"],
], [1.75, 2.3, 2.5], "Summary of the Dataset", align=["l", "l", "l"], size=9.5)
h2("5.3 Data Dictionary")
para(f"Table {TN['dict']} lists every variable with its meaning, type and role.")
dd = [["Datetime", "Calendar date of the observation", "datetime", "Calendar features"], ["City", "Monitoring city (5)", "categorical", "Feature (one-hot)"]]
for c, m in [("PM2.5", "Particles ≤ 2.5 µm"), ("PM10", "Particles ≤ 10 µm"), ("NO", "Nitric oxide"), ("NO2", "Nitrogen dioxide"), ("NOx", "Total nitrogen oxides"),
             ("NH3", "Ammonia"), ("CO", "Carbon monoxide"), ("SO2", "Sulphur dioxide"), ("O3", "Ozone"), ("Benzene", "Benzene"), ("Toluene", "Toluene"), ("Xylene", "Xylene")]:
    dd.append([c, f"{m} ({UNIT[c]})", "float", "Feature"])
dd += [["AQI", "Air Quality Index (0–500)", "float", "**Target (regression)**"], ["AQI_Bucket", "AQI category (6 levels)", "categorical", "**Target (classification)**"]]
table("dict", ["Variable", "Meaning (assumed unit)", "Type", "Role"], dd, [1.15, 2.85, 1.05, 1.5], "Data Dictionary", size=9)

# ======================================================================================================
# 6 CLEANING
# ======================================================================================================
h1("6. DATA CLEANING")
para("The raw file was audited before any transformation. Each check was implemented in code (Appendix A.2) and its result recorded, so that the report states what was found "
     "rather than what was assumed.")
h2("6.1 Missing Values")
para(f"None of the {R['raw_cols']} columns contains a missing value ({R['missing_cells']} missing cells in {num(R['raw_rows'] * R['raw_cols'])}). No imputation was needed. "
     f"The absence of any gaps over ten years and five cities is itself notable, because real monitoring records typically contain many missing readings.")
h2("6.2 Duplicate Records")
para(f"There are {R['dup_rows']} fully duplicated rows and {R['dup_keys']} duplicated (City, Datetime) pairs. After sorting by city and date, every city has consecutive daily "
     f"records with a constant one-day step, so the time series is complete and regular.")
h2("6.3 Data Types and Inconsistent Values")
para(f"`Datetime` was stored as text and was converted to `datetime64`; `AQI_Bucket` was converted to an ordered categorical variable (Good < Satisfactory < Moderate < Poor < Very Poor < Severe) "
     f"and city names were stripped of white space. Three validity rules were tested—no negative concentration, AQI within 0–500 and a known bucket label—and **no record violated any rule**.")
para(f"Three *consistency* checks gave a different picture (summarised in Figure {FN_['audit']}, Section 8.5). (1) PM2.5 is a subset of PM10, so PM2.5 must not exceed PM10; it does in **{pct(CON['PM2.5 greater than PM10'])}** of records. "
     f"(2) NOₓ includes NO₂, yet NOₓ < NO₂ in **{pct(CON['NOx smaller than NO2'])}** of records. (3) The supplied `AQI_Bucket` should be the CPCB band of the `AQI` value; it is not in "
     f"**{pct(CON['AQI_Bucket differs from CPCB band of AQI'])}** of records, which is what would be expected if the two columns were unrelated (about 83 % mismatch). These problems cannot be repaired: "
     f"the true values are unknown, and deleting {pct(CON['PM2.5 greater than PM10'])} of the rows would remove a large part of the data without any principled criterion. The records were "
     f"therefore **kept and flagged**, and Section 9 tests whether the flagged rows behave differently (they do not).")
h2("6.4 Outlier Handling")
o = R["outliers"]
para(f"Tukey’s rule (values beyond 1.5 × IQR from the quartiles) flags {R['outlier_total']} values across the 13 numeric columns (Appendix B.1). All variables are bounded and flat-topped, so no "
     f"observation lies beyond the fences; box plots show no isolated extremes. Exact zero readings occur only occasionally (between {min(R['exact_zero'].values())} and {max(R['exact_zero'].values())} per column). "
     f"They are permitted by the validity rules and were retained. **No observation was removed or winsorised.**")
h2("6.5 Before vs After Cleaning")
table("cleaning", ["Quality indicator", "Before cleaning", "After cleaning", "Action"], [
    ["Rows × columns", f"{num(R['raw_rows'])} × {R['raw_cols']}", f"{num(R['raw_rows'])} × {R['raw_cols']}", "None removed"],
    ["Missing cells", str(R["missing_cells"]), "0", "Not needed"],
    ["Duplicate rows", str(R["dup_rows"]), "0", "Not needed"],
    ["Datetime / AQI_Bucket type", "text", "datetime64 / ordered category", "Converted, sorted"],
    ["Validity-rule violations", "0", "0", "None found"],
    ["PM2.5 > PM10 records", pct(CON["PM2.5 greater than PM10"]), pct(CON["PM2.5 greater than PM10"]), "Retained, flagged"],
    ["NOx < NO2 records", pct(CON["NOx smaller than NO2"]), pct(CON["NOx smaller than NO2"]), "Retained, flagged"],
    ["Bucket ≠ CPCB band of AQI", pct(CON["AQI_Bucket differs from CPCB band of AQI"]), pct(CON["AQI_Bucket differs from CPCB band of AQI"]), "Retained, reported"],
], [1.9, 1.4, 1.65, 1.6], "Data Quality Before and After Cleaning", size=9.5)
para(f"Table {TN['cleaning']} shows that cleaning changed data types but removed no records; the important outcome of this stage is the documented list of consistency problems. "
     f"The cleaned file is saved as `data/cleaned_city_day.csv`.", size=10.5)

# ======================================================================================================
# 7 PREPROCESSING
# ======================================================================================================
h1("7. DATA PREPROCESSING")
para("Preprocessing converts the cleaned table into a numerical matrix for modelling. To prevent data leakage, every step that learns from the data (scaling, category encoding) "
     "is **fitted on the training set only** inside a scikit-learn `Pipeline`, and lagged variables use only information from earlier days.")
h2("7.1 Categorical Encoding")
para("`City` (5 levels) and `season` (Winter, Summer, Monsoon, Post-monsoon, derived from the month using the Indian climatic calendar) have no natural order and were **one-hot encoded** "
     "(`OneHotEncoder(handle_unknown='ignore')`). `AQI_Bucket` is an ordered category and is used only as the classification target, never as a feature. The date was decomposed "
     "into year, month, day-of-week and day-of-year.")
h2("7.2 Feature Scaling and Transformation")
para(f"The {R['n_num_feats']} numeric predictors were standardised with `StandardScaler`. Scaling is required for the linear and ridge models and harmless for tree-based models, so one common "
     f"preprocessor was used for all models. All variables are approximately uniform (|skewness| ≤ {fmt(max(abs(D[c]['Skewness']) for c in POLL + ['AQI']))}), hence no logarithmic or power "
     f"transformation was applied, and the target was modelled in its natural units.")
h2("7.3 Train-Test Split")
para(f"The records were split into a **training set of {num(R['n_train'])} rows (80 %)** and a **test set of {num(R['n_test'])} rows (20 %)** with `random_state = 42`, stratified on the "
     f"AQI category (mean AQI {fmt(R['aqi_train_mean'], 1)} in training, {fmt(R['aqi_test_mean'], 1)} in testing). The test set is used only for the final evaluation; tuning and model "
     f"selection use five-fold cross-validation on the training set. Because the data are a daily time series, two stricter designs are also reported: a **chronological split** "
     f"(train 2015–2022, test 2023–2024) and **leave-one-city-out** validation (Section 12.3). The lag-1 autocorrelation of the AQI is {fmt(R['acf']['lag1_aqi'], 3)}, so a random split does not leak "
     f"neighbouring days.")
h2("7.4 Final Feature Set")
para(f"The models use **{R['n_features_raw']} predictors** that expand to {R['n_features_encoded']} columns after encoding. *Numeric ({R['n_num_feats']}):* the 12 pollutants, pm_ratio, particulate_sum, btx_sum, nox_gap, year, month, "
     f"day_of_week, day_of_year. *Categorical (2):* City, season. **Targets:** AQI (regression) and AQI_Bucket (classification). Three lagged variables (previous-day AQI, previous-7-day mean "
     f"AQI and previous-day PM2.5) are added only in the ablation study (Section 12.4).")

# ======================================================================================================
# 8 EDA
# ======================================================================================================
h1("8. EXPLORATORY DATA ANALYSIS")
para("Exploration used the complete cleaned dataset for description only; no fitted quantity was passed to the models. Each chart answers a specific analytical question.")
h2("8.1 Univariate Analysis")
para("*Question: how are the AQI and the pollutants distributed?*", align="left", after=4)
code_box("""fig, ax = plt.subplots(1, 2, figsize=(9, 3.6), gridspec_kw={"width_ratios": [2.3, 1]})
sns.histplot(df["AQI"], bins=50, color=C_MAIN, edgecolor="white", ax=ax[0])
ax[0].axhline(len(df) / 50, color=C_RED, ls="--", label="Expected count if uniform")
sns.boxplot(y=df["AQI"], color=C_MAIN, width=0.4, ax=ax[1])""")
figure("aqi", "fig01_aqi_distribution.png", 5.9, "Distribution of the AQI (histogram with the count expected under a uniform distribution, and box plot)")
para(f"The AQI is spread evenly over its whole range of {D['AQI']['Min']:.1f}–{D['AQI']['Max']:.1f}: the histogram is flat and follows the count expected for a uniform distribution "
     f"(dashed line). The mean ({fmt(D['AQI']['Mean'], 1)}) and median ({fmt(D['AQI']['Median'], 1)}) coincide, the standard deviation is {fmt(D['AQI']['Std'], 1)} (a uniform variable on 0–500 has 144.3), skewness is "
     f"{fmt(D['AQI']['Skewness'])} and the 95 % confidence interval of the mean is {fmt(R['aqi_ci95'][0], 1)}–{fmt(R['aqi_ci95'][1], 1)}. Real AQI data are right-skewed with most days at moderate values.")
figure("pollutants", "fig02_pollutant_distributions.png", 5.9, "Distributions of the twelve pollutants")
para(f"All twelve pollutants are also flat between zero and a fixed upper limit (for example PM2.5 up to {D['PM2.5']['Max']:.0f} µg/m³, PM10 up to {D['PM10']['Max']:.0f}, CO up to {D['CO']['Max']:.0f} mg/m³). "
     f"Their skewness is essentially zero ({fmt(min(D[c]['Skewness'] for c in POLL))} to {fmt(max(D[c]['Skewness'] for c in POLL))}) and their medians equal half the maximum. Real pollutant concentrations are right-skewed and log-normal-like. A median PM2.5 "
     f"of {D['PM2.5']['Median']:.0f} µg/m³ in *every* city would in addition imply extreme pollution in Bangalore or Chennai.")
h2("8.2 Categorical Analysis")
para("*Question: does the AQI differ between cities, and how are the AQI categories distributed?*", align="left", after=4)
code_box("""cty = df.groupby("City")["AQI"].agg(["mean", "std", "count"])
cty["ci95"] = 1.96 * cty["std"] / np.sqrt(cty["count"])
ax[0].errorbar(cty["mean"], range(len(cty)), xerr=cty["ci95"], fmt="o", capsize=4)
ax[1].bar(range(6), df["AQI_Bucket"].value_counts().reindex(BUCKET_ORDER))""")
figure("city", "fig03_city_and_bucket.png", 6.2, "(a) Mean AQI by city with 95 % confidence intervals and (b) number of records in each AQI category")
cs_ = R["city_stats"]; hi_c = max(cs_, key=lambda k: cs_[k]["mean"]); lo_c = min(cs_, key=lambda k: cs_[k]["mean"])
para(f"City means differ by only {fmt(cs_[hi_c]['mean'] - cs_[lo_c]['mean'], 1)} AQI points ({lo_c}: {fmt(cs_[lo_c]['mean'], 1)}; {hi_c}: {fmt(cs_[hi_c]['mean'], 1)}) and all confidence intervals overlap the overall mean "
     f"of {fmt(D['AQI']['Mean'], 1)}. Delhi, Kolkata, Mumbai, Chennai and Bangalore are indistinguishable, although in reality Delhi’s air is far more polluted than Bangalore’s. The six categories "
     f"each contain 16–17 % of the records (2,947–3,121 days), whereas real data are dominated by a few categories. The ANOVA in Section 9 confirms that city has no effect.")
h2("8.3 Bivariate / Relationship Analysis")
para("*Question: is the AQI related to the principal pollutants?*", align="left", after=4)
code_box("""samp = df.sample(5000, random_state=42)
for a, c in zip(ax, ["PM2.5", "PM10", "NO2"]):
    a.scatter(samp[c], samp["AQI"], s=5, alpha=0.25, color=C_GREY)
    b = df.groupby(pd.cut(df[c], 12), observed=True).agg(x=(c, "mean"), y=("AQI", "mean"))
    a.plot(b["x"], b["y"], color=C_RED, marker="o")                # binned mean""")
figure("scatter", "fig04_aqi_vs_pollutants.png", 6.3, "AQI versus PM2.5, PM10 and NO₂ (5,000 random records; red line: binned mean)")
para(f"The scatter plots are shapeless clouds and the binned-mean curves are horizontal: PM2.5 (r = {fmt(cs('PM2.5')['Pearson r'], 3)}), PM10 (r = {fmt(cs('PM10')['Pearson r'], 3)}) and NO₂ "
     f"(r = {fmt(cs('NO2')['Pearson r'], 3)}) have no relationship with the AQI. Under the CPCB method the AQI is defined by these pollutants (the highest sub-index), so a strong positive "
     f"relationship—especially with PM2.5 and PM10—is expected. Its absence means that the supplied AQI cannot have been calculated from the supplied pollutants.")
h2("8.4 Correlation Analysis")
para("*Question: are any variables linearly related, and is multicollinearity a concern?*", align="left", after=4)
code_box("""corr = df[POLL + ["AQI"]].corr()
mask = np.triu(np.ones_like(corr, dtype=bool), k=1)
sns.heatmap(corr, mask=mask, annot=True, fmt=".2f", cmap="RdBu_r", vmin=-1, vmax=1, center=0)""")
figure("heat", "fig05_correlation_heatmap.png", 5.5, "Correlation heat-map of the pollutants and the AQI (Pearson r)")
para(f"Every off-diagonal coefficient is close to zero: the largest absolute correlation among all 13 variables is {fmt(R['max_abs_corr_all'], 3)}, and the largest among the predictors is "
     f"{fmt(R['max_abs_corr_features'], 3)}. Multicollinearity is therefore absent—but so is the strong co-movement seen in real data, where PM2.5 and PM10 typically correlate strongly and NO, NO₂ "
     f"and NOₓ move together because they are chemically linked. Here NOₓ is unrelated to NO and NO₂.")
h2("8.5 Other Figures")
para("*Question: does the AQI show trend, seasonality or persistence, and is the AQI category consistent with the AQI?*", align="left", after=4)
code_box("""monthly = df.set_index("Datetime").groupby("City")["AQI"].resample("MS").mean().unstack(0)
acf = lambda x, k: (x[:-k] * x[k:]).sum() / (x * x).sum()          # x centred; bound = 1.96 / sqrt(n)
ct_b = pd.crosstab(df["AQI_Bucket"], band_from_aqi, normalize="index") * 100""")
figure("time", "fig06_time_structure.png", 6.3, "(a) Monthly mean AQI by city, 2015–2024 and (b) autocorrelation of the daily AQI averaged over cities")
para(f"Monthly means fluctuate randomly around {fmt(D['AQI']['Mean'], 0)} in all five cities, with no annual cycle and no trend, whereas real Indian cities show a pronounced winter peak. "
     f"The autocorrelation at every lag from 1 to 30 days stays inside the 95 % bound of ±{fmt(R['acf']['bound'], 3)} (largest |ACF| = {fmt(R['acf']['max_abs_aqi'], 3)}; lag 1: {fmt(R['acf']['lag1_aqi'], 3)}), "
     f"so yesterday’s AQI says nothing about today’s—another property that real pollution series do not have.")
figure("bucket", "fig07_bucket_consistency.png", 6.3, "(a) AQI within each supplied category and (b) share of each supplied category falling in each CPCB band implied by the AQI value")
para(f"If `AQI_Bucket` were derived from `AQI`, the box plots would be stacked in increasing order and the heat-map would be diagonal. Instead the six boxes overlap completely and each "
     f"supplied category is spread across all bands in proportion to the band width (about 10 %, 10 %, 20 %, 20 %, 20 %, 20 %). The category and the AQI are therefore practically independent columns. "
     f"Mean AQI by category ranges only from {fmt(bmeans.min(), 1)} to {fmt(bmeans.max(), 1)}, and not in category order.")
figure("audit", "fig08_consistency_audit.png", 4.9, "Consistency audit of the supplied data (share of records violating each check)")
para(f"Figure {FN_['audit']} summarises the consistency problems described in Section 6.3: physically impossible pollutant pairs occur in {pct(CON['PM2.5 greater than PM10'])} (PM2.5 > PM10) and {pct(CON['NOx smaller than NO2'])} (NOₓ < NO₂) of the records, "
     f"and both the supplied category and the AQI itself disagree with what the CPCB method gives for the supplied pollutants in more than 80 % of the records.")

# ======================================================================================================
# 9 STATISTICS
# ======================================================================================================
h1("9. STATISTICAL ANALYSIS")
para(f"Table {TN['desc']} gives descriptive statistics and the p-value of a Kolmogorov–Smirnov (KS) test of the null hypothesis that each variable is uniformly distributed between its minimum and maximum.", keep=True)
rows = []
for c in POLL + ["AQI"]:
    d = D[c]; rows.append([NICEP.get(c, c), fmt(d["Mean"]), fmt(d["Median"]), fmt(d["Std"]), fmt(d["Min"]), fmt(d["Max"]), fmt(d["Skewness"]), fmt(R["ks"][c]["p"], 2)])
table("desc", ["Variable", "Mean", "Median", "Std. dev.", "Min", "Max", "Skewness", "KS p (uniform)"], rows, [1.05, 0.75, 0.75, 0.8, 0.6, 0.7, 0.75, 1.0],
      "Descriptive Statistics and Test of Uniformity", align=["l"] + ["r"] * 7, size=9, bold_rows=(12,))
ks_rej = [c for c in POLL + ["AQI"] if R["ks"][c]["p"] <= 0.05]
ks_note = "" if not ks_rej else "(" + ", ".join(f"{NICEP.get(c, c)}: p = {R['ks'][c]['p']:.3f}" for c in ks_rej) + " — a marginal deviation that would not survive a correction for 13 tests) "
para(f"For every variable the mean and median are almost identical and the skewness is near zero. The KS test does **not** reject a uniform distribution for {n_uniform} of the 13 variables (p > 0.05), "
     f"{ks_note}and normality is rejected for all of them (D’Agostino–Pearson p < 0.001). Each pollutant’s mean is about half of its maximum (for example PM2.5: {fmt(D['PM2.5']['Mean'], 1)} vs {D['PM2.5']['Max']:.0f}), "
     f"the signature of a uniform distribution starting at zero. A variable that is uniform on a fixed interval is what a random-number generator produces, not what an instrument measures.")
rows = []
for c in POLL:
    v = cs(c); rows.append([NICEP[c], fmt(v["Pearson r"], 4), fmt(v["p (Pearson)"], 3), fmt(v["Spearman rho"], 4), fmt(v["p (Spearman)"], 3), fmt(v["Mutual info"], 4)])
table("corr", ["Pollutant", "Pearson r", "p-value", "Spearman ρ", "p-value", "Mutual information"], rows, [1.2, 1.0, 0.9, 1.05, 0.9, 1.5],
      "Association of Each Pollutant with the AQI (n = 18,265)", align=["l"] + ["r"] * 5, size=9.5)
para(f"No pollutant is significantly correlated with the AQI (all p > 0.13; smallest |r| ≈ 0.0006, largest {fmt(max(abs(cs(c)['Pearson r']) for c in POLL), 4)}). With 12 tests the Bonferroni threshold is α = {R['alpha_bonf']:.4f}, "
     f"and {R['n_sig_bonf']} correlations reach it ({R['n_sig_nominal']} reach 0.05 without correction). Pearson and Spearman coefficients agree, and the mutual information (which captures non-linear "
     f"dependence) is zero for most variables and ≤ 0.008 nats for the rest, at the level of estimation noise. With n = 18,265 the study had 80 % power to detect a correlation as small as "
     f"|r| = {fmt(R['r_detect'], 3)}; any linear or monotone relation that would explain more than about 0.05 % of the AQI variance would therefore have been found.")
rows = []
for t in tests:
    kw = "–" if t["Kruskal-Wallis p"] is None else fmt(t["Kruskal-Wallis p"], 3)
    rows.append([t["Test"].replace("ANOVA: AQI across ", "ANOVA: AQI by ").replace("Welch t-test: AQI, rows with PM2.5 > PM10 vs others", "Welch t: AQI, PM2.5>PM10 rows vs others").replace("Chi-square: AQI bucket vs band implied by AQI", "Chi-square: bucket vs band implied by AQI"),
                 t["Statistic"], fmt(t["p-value"], 4), t["Effect"], kw])
table("tests", ["Test", "Statistic", "p-value", "Effect size", "Rank-test p"], rows, [2.45, 1.3, 0.7, 1.2, 0.9],
      "Hypothesis Tests (H₀: no difference / no association; α = 0.05)", align=["l", "l", "r", "l", "r"], size=8.5)
para(f"AQI does not differ between cities ({ptxt(t_city['p-value'])}), years (p = {t_year['p-value']:.2f}), months (p = {t_month['p-value']:.2f}), seasons (p = {t_season['p-value']:.2f}) or weekdays and weekends "
     f"(p = {t_wkend['p-value']:.2f}); the category is independent of city (p = {t_chi_city['p-value']:.2f}); rows with PM2.5 > PM10 have the same mean AQI as the others (p = {t_viol['p-value']:.2f}); and "
     f"the AQI is unrelated to the previous day’s AQI (r = {t_lag['Statistic'].split('= ')[1]}). Rank-based tests agree. The only two statistically detectable results involve the supplied category: "
     f"the ANOVA of AQI by category ({ptxt(t_bucket['p-value'])}, survives a Bonferroni correction for 10 tests) and the χ² test of category against implied band (p = {t_chi_band['p-value']:.3f}, does not survive). "
     f"Both effects are practically negligible: η² = 0.0012 means that the category explains 0.12 % of the AQI variance, and the mean AQI by category is not ordered "
     f"(Good {bmeans['Good']:.0f}, Satisfactory {bmeans['Satisfactory']:.0f}, Moderate {bmeans['Moderate']:.0f}, Poor {bmeans['Poor']:.0f}, Very Poor {bmeans['Very Poor']:.0f}, Severe {bmeans['Severe']:.0f}). "
     f"A failure to reject H₀ is not proof of equality, but the sample is large enough to have detected differences of a few AQI points.")

# ======================================================================================================
# 10 FEATURE ENGINEERING
# ======================================================================================================
h1("10. FEATURE ENGINEERING")
para(f"New variables were derived to give the models every reasonable chance of finding signal (Table {TN['feat']}): calendar parts and season (to capture trend, seasonality and weekday effects), "
     f"chemistry-motivated combinations of pollutants, and past-only lagged variables (to test persistence). Each is computed row by row or from earlier days of the same city, so nothing from the "
     f"test period leaks into the training features.")
fd = [["year, month, day_of_week, day_of_year", "Calendar parts of Datetime", "Trend, seasonality, weekly effects", "Yes"],
      ["season", "Winter / Summer / Monsoon / Post-monsoon", "Indian climatic seasons", "Yes"],
      ["pm_ratio", "PM2.5 ÷ (PM10 + 1)", "Fine-particle fraction", "Yes"],
      ["particulate_sum", "PM2.5 + PM10", "Total particulate load", "Yes"],
      ["btx_sum", "Benzene + Toluene + Xylene", "Aromatic VOC load", "Yes"],
      ["nox_gap", "NOx − NO − NO2", "Nitrogen-oxide consistency", "Yes"],
      ["aqi_lag1, aqi_roll7, pm25_lag1", "Previous-day AQI; mean AQI of previous 7 days; previous-day PM2.5", "Persistence", "Ablation only"]]
table("feat", ["Feature", "Definition", "Rationale", "In final model?"], fd, [1.75, 2.2, 1.6, 1.0], "Engineered Features", size=9)
para(f"A further variable, the **reference AQI** (`AQI_ref`), was computed from the pollutants with the CPCB National AQI method: each of seven pollutants (PM2.5, PM10, NO₂, O₃, CO, SO₂, NH₃) is "
     f"converted to a sub-index by linear interpolation between the CPCB breakpoints (Appendix Table {TN['bp']}), and the reference AQI is the highest sub-index: "
     f"AQI_ref = max over pollutants of I(C). It is **not** a model input. It serves as a positive control (Section 12.5) and as a benchmark for the supplied AQI: the correlation between "
     f"the supplied AQI and the reference AQI is {fmt(R['aqi_ref_corr'], 3)}, and they differ by more than 50 points in {pct(R['aqi_ref_diff_gt50'])} of records.")

# ======================================================================================================
# 11 MODEL DEVELOPMENT
# ======================================================================================================
h1("11. MODEL DEVELOPMENT")
h2("11.1 Problem Formulation")
para("Two supervised problems were formulated on the same features: **regression** of the continuous AQI (0–500) and **classification** of the six-level AQI_Bucket. A third, binary "
     "problem (AQI above 300) is used to compute a ROC-AUC. Every result is compared with a naïve baseline, because a model is only meaningful if it beats a trivial one.")
h2("11.2 Model Selection")
para("Regression models of increasing flexibility were compared in one pipeline: a **mean baseline** (predicts the training mean), **linear regression**, **ridge regression** (L2-regularised linear model), "
     "a **decision tree**, a **random forest** (Breiman, 2001) and **histogram-based gradient boosting** (Friedman, 2001). A deliberately unregularised random forest (fully grown trees) was added as a "
     "diagnostic to show what a flexible model does when it is free to fit noise. For classification, a random-guess and a majority-class baseline were compared with logistic regression, "
     "a random forest and gradient boosting. Hyper-parameters were tuned by randomised search with cross-validation on the training set, and the **final model was chosen by the lowest "
     "cross-validated RMSE among the tuned models, never by the test set**.")
h2("11.3 Training the Model")
code_box("""X_train, X_test, y_train, y_test = ...                     # 80/20 split, stratified on AQI_Bucket, random_state=42
prep = ColumnTransformer([("num", StandardScaler(), NUM_FEATS),
                          ("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False), CAT_FEATS)])
gb = Pipeline([("prep", prep), ("model", HistGradientBoostingRegressor(early_stopping=False, random_state=42))])
search = RandomizedSearchCV(gb, {"model__learning_rate": [0.01, 0.03, 0.1], "model__max_iter": [50, 150, 300],
                                 "model__max_leaf_nodes": [4, 8, 15], "model__min_samples_leaf": [50, 100, 300],
                                 "model__l2_regularization": [0.0, 10.0]},
                            n_iter=12, cv=KFold(5, shuffle=True, random_state=42),
                            scoring="neg_root_mean_squared_error", random_state=42)
search.fit(X_train, y_train)""")
bp = R["best_params"]
ridge_note = ("The search chose the **largest** regularisation strength offered (alpha = 100,000), which shrinks all coefficients to zero and makes ridge regression predict the training mean. " if FN == "Ridge" and bp["Ridge"]["alpha"] >= 100000 else "")
para(f"Table {TN['hyper']} lists the tuned settings. The cross-validated RMSE was lowest for the **{FN}** model, which was therefore selected as the final model. {ridge_note}The selection is "
     f"nevertheless almost arbitrary: the tuned models differ in CV RMSE by less than {fmt(max(MR[m]['CV RMSE'] for m in ['Ridge', 'Decision Tree', 'Random Forest', 'Gradient Boosting']) - min(MR[m]['CV RMSE'] for m in ['Ridge', 'Decision Tree', 'Random Forest', 'Gradient Boosting']), 2)} AQI points on a scale of 500.")
rows = [["Ridge", "alpha [1 … 100,000]", "6 / 5-fold", ", ".join(f"{k}={v}" for k, v in bp["Ridge"].items())],
        ["Decision Tree", "max_depth [3–None]; min_samples_leaf [10–500]", "8 / 5-fold", ", ".join(f"{k}={v}" for k, v in bp["Decision Tree"].items())],
        ["Random Forest", "max_depth; min_samples_leaf [20–200]; max_features [0.33, 0.6]", "4 / 3-fold", ", ".join(f"{k}={v}" for k, v in bp["Random Forest"].items())],
        ["Gradient Boosting", "learning_rate; max_iter; max_leaf_nodes; min_samples_leaf; l2", "12 / 5-fold", ", ".join(f"{k}={v}" for k, v in bp["Gradient Boosting"].items())]]
table("hyper", ["Model", "Search space", "Draws / CV", "Best setting"], rows, [1.15, 2.35, 0.85, 2.2], "Hyper-parameter Search and Selected Settings", size=8.5)

# ======================================================================================================
# 12 EVALUATION
# ======================================================================================================
h1("12. MODEL EVALUATION")
para(f"Models were evaluated on the untouched test set of {num(R['n_test'])} records. **MAE** and **RMSE** measure the typical error in AQI points, **MSE** is the mean squared error, and **R²** is the share of "
     f"variance explained (1 = perfect, 0 = no better than predicting the mean, negative = worse than the mean).")
h2("12.1 Regression Evaluation")
order = ["Baseline (mean)", "Linear Regression", "Ridge", "Decision Tree", "Gradient Boosting", "Random Forest", "Random Forest (unpruned)"]
rows = []
for n in order:
    m = MR[n]; rows.append([n + (" (final)" if n == FN else ""), fmt(m["CV RMSE"], 2), fmt(m["Test MAE"], 2), fmt(m["Test RMSE"], 2), fmt(m["Test R2"], 4), fmt(m["Train R2"], 3)])
table("reg", ["Model", "CV RMSE", "Test MAE", "Test RMSE", "Test R²", "Train R²"], rows, [2.2, 0.8, 0.85, 0.9, 0.85, 0.85],
      f"Regression Performance for the Supplied AQI (test set, n = {num(R['n_test'])})", align=["l"] + ["r"] * 5, size=9.5, bold_rows=(order.index(FN),))
para(f"No model outperforms the naïve baseline. The mean baseline has R² = {fmt(base['Test R2'], 4)} and an RMSE of {fmt(base['Test RMSE'], 2)}, essentially the standard deviation of the AQI. "
     f"Every other model has a test R² between {fmt(min(MR[m]['Test R2'] for m in order if m != 'Baseline (mean)'), 3)} and {fmt(max_test_r2, 4)}—that is, zero within estimation error. The selected {FN} model has RMSE "
     f"{fmt(T['RMSE'], 2)}, MAE {fmt(T['MAE'], 2)} and R² = {fmt(T['R2'], 4)}. A bootstrap over the test set gives a 95 % confidence interval for its R² of [{fmt(BOOT['r2_ci'][0], 4)}, {fmt(BOOT['r2_ci'][1], 4)}] and for its MSE improvement over the mean baseline of "
     f"[{fmt(BOOT['dmse_ci'][0], 0)}, {fmt(BOOT['dmse_ci'][1], 0)}] — an interval that contains zero. The model is therefore statistically indistinguishable from predicting the mean. Its predictions "
     f"(Figure {FN_['pred']}a) form a narrow horizontal band around {fmt(R['aqi_train_mean'], 0)} regardless of the actual AQI, and its residuals simply reproduce the uniform spread of the target.")
figure("models", "fig09_model_comparison.png", 6.2, "Training and test R² of all regression models (test R² is zero for every model; the unpruned forest fits only its training data)")
figure("pred", "fig10_predicted_vs_actual.png", 6.3, f"Final {FN} model: (a) predicted vs actual AQI, (b) residual distribution, (c) residuals against predictions")
h2("12.2 Classification Evaluation")
para(f"The same features were used to predict the six-level `AQI_Bucket`. Chance accuracy is 1/6 = {pct(1 / 6)}, and the majority-class rule gives {pct(CLS['models']['Majority class']['Test accuracy'])} (Table {TN['clf']}).")
crows = []
for n, v in CLS["models"].items():
    crows.append([n, fmt(v["CV accuracy"], 4), fmt(v["Test accuracy"], 4), fmt(v["Test macro-F1"], 4), fmt(v["Train accuracy"], 3)])
table("clf", ["Model", "CV accuracy", "Test accuracy", "Test macro-F1", "Train accuracy"], crows, [2.35, 1.0, 1.05, 1.1, 1.05],
      "Classification of AQI_Bucket (6 classes)", align=["l"] + ["r"] * 4, size=9.5)
figure("cm", "fig11_confusion_matrix.png", 4.6, f"Confusion matrix of the best classifier ({CLS['best']}) on the test set")
rep = CLS["report"]; rows = []
for l in CLS["labels"]:
    r_ = rep[l]; rows.append([l, fmt(r_["precision"], 3), fmt(r_["recall"], 3), fmt(r_["f1-score"], 3), str(int(r_["support"]))])
rows.append(["Accuracy / macro F1", "", "", f"{fmt(CLS['accuracy'], 3)} / {fmt(CLS['macro_f1'], 3)}", str(CLS["n_test"])])
table("clfrep", ["AQI category", "Precision", "Recall", "F1-score", "Support"], rows, [2.2, 1.0, 1.0, 1.4, 0.9], f"Per-class Performance of the Best Classifier ({CLS['best']})", align=["l"] + ["r"] * 4, size=9.5, bold_rows=(6,))
para(f"The best classifier by cross-validation ({CLS['best']}) is correct for {CLS['n_correct']} of {CLS['n_test']} test records ({pct(CLS['accuracy'], 2)}), close to the {pct(1 / 6)} expected from guessing; a one-sided binomial test "
     f"against chance gives p = {fmt(CLS['binom_p'], 2)}. Precision, recall and F1 are near 0.17 for every class, and the confusion matrix has no diagonal structure. The random forest classifier memorises the training set (training accuracy {fmt(CLS['models']['Random Forest']['Train accuracy'], 3)}) yet is at chance on the test set, another sign of over-fitting to noise. For the binary task “AQI above 300” "
     f"(prevalence {pct(CLS['high_share'])}), the ROC-AUC is {fmt(CLS['auc'], 3)} (95 % bootstrap CI {fmt(CLS['auc_ci'][0], 3)}–{fmt(CLS['auc_ci'][1], 3)}), where 0.5 means no discrimination. The classification results therefore match the regression results.")
h2("12.3 Overfitting, Underfitting and Significance")
para(f"The *unpruned* random forest illustrates the danger of trusting a good training score: it explains {pct(unp['Train R2'], 0)} of the training variance (R² = {fmt(unp['Train R2'], 3)}, RMSE {fmt(unp['Train RMSE'], 1)}) but its test R² is "
     f"{fmt(unp['Test R2'], 3)} (RMSE {fmt(unp['Test RMSE'], 1)}). It has memorised random noise, which is the definition of over-fitting. The regularised models show the opposite pattern: their training and test "
     f"scores are both zero, which is not under-fitting of a real relationship (more flexible models did not find one) but the absence of one.")
para(f"To test formally whether any signal exists, a **permutation test** was run: a gradient-boosting model was cross-validated on the real AQI ({PERM['n']} permutations of the targets were used to build the null "
     f"distribution). The real-target cross-validated R² of {fmt(PERM['score'], 4)} lies inside the null distribution (mean {fmt(PERM['null_mean'], 4)}, SD {fmt(PERM['null_std'], 4)}; Figure {FN_['perm']}), with a p-value of {fmt(PERM['p'], 2)}. "
     f"There is no evidence that the features contain information about the AQI.")
figure("perm", "fig12_permutation_test.png", 4.7, "Permutation test: cross-validated R² with real targets (red line) compared with 40 shuffled-target runs")
rows = [[r_["Validation design"], fmt(r_["R2"], 4), fmt(r_["RMSE"], 2)] for r_ in R["robustness"]]
table("robust", ["Validation design", "R²", "RMSE"], rows, [3.9, 1.1, 1.1], f"Final Model ({FN}) under Different Validation Designs", align=["l", "r", "r"], size=9.5)
para(f"Table {TN['robust']} shows that R² is zero under every validation design: random hold-out, cross-validation, chronological split (test R² {fmt(rob_time['R2'], 4)} against RMSE {fmt(rob_time['RMSE'], 1)} for the "
     f"training mean, {fmt(R['time_baseline']['RMSE'], 1)}) and leave-one-city-out ({fmt(rob_grp['R2'], 4)}). Predictions are equally uninformative for future years and for cities never seen in training.")
h2("12.4 Feature Importance and Ablation")
rows = [[a["Feature group"], str(a["n_features"]), fmt(a["CV R2"], 4), fmt(a["CV RMSE"], 2)] for a in R["ablation"]]
table("ablation", ["Feature group (gradient boosting, 5-fold CV)", "Features", "CV R²", "CV RMSE"], rows, [3.6, 0.8, 0.9, 0.9],
      "Ablation: Predictive Value of Groups of Variables for the Supplied AQI", align=["l", "r", "r", "r"], size=9)
para(f"None of the seven feature groups—pollutants, the three main pollutants alone, city, calendar, lagged AQI or everything together—achieves a positive cross-validated R²: "
     f"all values lie between {fmt(min(a['CV R2'] for a in R['ablation']), 4)} and {fmt(max(a['CV R2'] for a in R['ablation']), 4)}, i.e. marginally worse than predicting the mean. Adding yesterday’s AQI does not help either, confirming the absence of persistence. "
     f"Permutation importance of the final model on the test set is zero for all features (largest absolute value {fmt(max(abs(i['importance']) for i in imp), 3)} AQI points; Appendix Table {TN['imp']}).")
h2("12.5 Positive Control: the Pipeline Can Find Signal When It Exists")
para(f"A null result is only convincing if the same method would have found a real relationship. The identical pipeline, splits and features were therefore applied to the **reference AQI** (`AQI_ref`), which is "
     f"defined by the pollutants (Section 10). Table {TN['pc']} shows that the models recover it almost perfectly.")
rows = [[n, fmt(v["Test MAE"], 2), fmt(v["Test RMSE"], 2), fmt(v["Test R2"], 4)] for n, v in pcm.items()]
table("pc", ["Model (target: reference AQI)", "Test MAE", "Test RMSE", "Test R²"], rows, [2.9, 1.1, 1.1, 1.0], "Positive Control: Predicting the CPCB-computed Reference AQI", align=["l", "r", "r", "r"], size=9.5,
      bold_rows=(list(pcm).index(pc_best),))
figure("pc", "fig13_positive_control.png", 6.3, f"Permutation importance: (a) final model for the supplied AQI (no feature matters) and (b) {pc_best} for the reference AQI")
top_pc = PC["imp"]
para(f"For the reference AQI, {pc_best} reaches R² = {fmt(pcm[pc_best]['Test R2'], 4)} and RMSE = {fmt(pcm[pc_best]['Test RMSE'], 1)}, and linear regression reaches R² = {fmt(pcm['Linear Regression']['Test R2'], 3)} because the reference AQI is a maximum of piece-wise "
     f"linear sub-indices. Its most important features are {top_pc[0]['feature']} and {top_pc[1]['feature']} (Figure {FN_['pc']}b), as the CPCB method implies, whereas no feature matters for the supplied AQI (Figure {FN_['pc']}a). "
     f"The pipeline therefore works; the failure to predict the supplied AQI is a property of the supplied AQI column.")

# ======================================================================================================
# 13-18
# ======================================================================================================
h1("13. RESULTS AND FINDINGS")
numbered([
    f"**The data are complete but internally inconsistent.** There are no missing or duplicate records, but PM2.5 exceeds PM10 in {pct(CON['PM2.5 greater than PM10'])} of records, NOₓ is below NO₂ in {pct(CON['NOx smaller than NO2'])}, and the AQI category matches "
    f"the band implied by the AQI in only {pct(1 - CON['AQI_Bucket differs from CPCB band of AQI'])} (Section 6.3, Figure {FN_['audit']}).",
    f"**All variables behave like independent uniform random numbers.** KS tests do not reject uniformity for {n_uniform} of 13 variables; the largest absolute correlation between any two variables is {fmt(R['max_abs_corr_all'], 3)} (Table {TN['desc']}, Figure {FN_['heat']}).",
    f"**The AQI is unrelated to the pollutants, city, calendar and its own past.** Pollutant correlations are ≤ {fmt(max(abs(cs(c)['Pearson r']) for c in POLL), 3)} (none significant after Bonferroni correction); ANOVA finds no city, year, month, season or weekday effect; "
    f"autocorrelation is within the 95 % noise bound (Tables {TN['corr']}–{TN['tests']}, Figure {FN_['time']}).",
    f"**No model predicts the supplied AQI or its category.** Test R² ranges from {fmt(min(MR[m]['Test R2'] for m in order if m != 'Baseline (mean)'), 3)} to {fmt(max_test_r2, 4)}; the final {FN} has R² = {fmt(T['R2'], 4)} (CI [{fmt(BOOT['r2_ci'][0], 4)}, {fmt(BOOT['r2_ci'][1], 4)}]); "
    f"classification accuracy is {pct(CLS['accuracy'])} versus {pct(1 / 6)} for chance and AUC is {fmt(CLS['auc'], 2)} (Tables {TN['reg']}–{TN['clf']}).",
    f"**The absence of signal is statistically confirmed.** A permutation test gives p = {fmt(PERM['p'], 2)}; results are identical for chronological and leave-one-city-out validation; a fully grown forest over-fits noise "
    f"(train R² {fmt(unp['Train R2'], 2)}, test R² {fmt(unp['Test R2'], 3)}) (Section 12.3, Table {TN['robust']}).",
    f"**The pipeline is valid.** Applied to a reference AQI computed from the pollutants with the CPCB method, it reaches R² = {fmt(pcm[pc_best]['Test R2'], 4)} with {pc_best}, identifying PM2.5 and PM10 as the drivers (Table {TN['pc']}, Figure {FN_['pc']}).",
])

h1("14. DISCUSSION")
para(f"The central finding is negative but informative: the supplied AQI cannot be predicted from the supplied variables, and this is a property of the data, not of the models. Six regression models of "
     f"very different flexibility, two classification tasks, three validation designs, a permutation test and an ablation study all agree that the features contain no information about the AQI. "
     f"The positive control shows that the same code recovers a real pollutant-to-AQI rule almost perfectly (R² = {fmt(pcm[pc_best]['Test R2'], 4)}), which rules out coding errors and a broken pipeline as explanations.")
para("The evidence explains why. Every variable is uniformly distributed on a fixed interval and independent of all others; city means, seasons and years are identical; there is no autocorrelation; and the supplied AQI category "
     "is unrelated to the supplied AQI. These are the properties of independently generated random numbers, not of measurements of a physical system in which pollutants share sources and weather, cities "
     "differ, winters are worse and yesterday’s air predicts today’s. The physically impossible values (PM2.5 above PM10, NOₓ below NO₂) point the same way. Under the CPCB rule the AQI is a function of the "
     "pollutant concentrations; a correlation of about zero between the two therefore means that the AQI column was not derived from the pollutant columns.")
para(f"Reporting this outcome honestly is the appropriate scientific response. It would have been easy to publish the R² of an over-fitted forest on the training data ({fmt(unp['Train R2'], 2)}), or to accept a slightly positive test score "
     "from a single random split; the bootstrap intervals, permutation test and unpruned-forest diagnostic show why both would be wrong. For practical use, the results imply that models built on this file "
     "should not be used to estimate, monitor or forecast air quality, and that the file should be checked against its source before being used for anything else.")

h1("15. LIMITATIONS")
numbered([
    "**Data provenance and realism.** The dataset’s statistical properties indicate that it was not produced by measurement (Section 14). Conclusions apply to the supplied file, not to the real air quality of the five cities, and no independent real-world data were available for validation.",
    "**Undocumented metadata.** Units, monitoring stations, averaging periods and the AQI calculation used for the supplied AQI are not documented; CPCB units were assumed.",
    "**Reference AQI is an approximation.** The reference AQI applies CPCB breakpoints to daily values (the official method uses 24-hour or 8-hour averages), extends the top band of each pollutant by the width of the preceding band and caps the index at 500. It is used only as a positive control.",
    "**Resolution of tests.** The permutation test used 40 permutations (smallest possible p ≈ 0.024), and one random split was used for the headline result, supported by bootstrap, chronological and city-held-out checks. Tuning searches were limited by computing resources (one CPU).",
    "**Scope.** Only five cities and one target definition were studied; no external variables (weather, emissions, traffic) were available, so forecasting could not be assessed.",
])

h1("16. CONCLUSION")
para(f"This project examined whether the daily AQI of five Indian cities can be predicted with machine learning. After a full audit, the data were found to be complete but internally inconsistent and statistically "
     f"equivalent to independent uniform random numbers. Every model—linear, regularised, tree-based and boosted—achieved a test R² of about zero (final {FN}: {fmt(T['R2'], 4)}), classifiers performed at chance "
     f"({pct(CLS['accuracy'])} vs {pct(1 / 6)}), and a permutation test found no signal. A positive control showed that the identical pipeline recovers an AQI computed with the CPCB method (R² = {fmt(pcm[pc_best]['Test R2'], 4)}), so the null "
     f"result is a property of the supplied AQI column. The project met its objectives: it delivered a complete, leakage-free workflow, a rigorous statistical assessment and honest, actionable "
     f"recommendations. Its main lesson is that validating the data and the pipeline is as important as fitting a model.")

h1("17. RECOMMENDATIONS AND FUTURE WORK")
h2("17.1 Recommendations")
numbered([
    "**Verify the dataset’s provenance before any operational use.** Confirm with the data owner (or the IDRA instructors) that `P_8_city_day.csv` is the intended file and how the AQI column was produced; the supplied AQI should not be used to estimate or communicate air quality.",
    f"**Compute the AQI from raw pollutants with the official CPCB rule** (maximum sub-index) instead of learning it from this file. The positive control shows that a tree ensemble reproduces the rule with R² = {fmt(pcm[pc_best]['Test R2'], 4)}, but the explicit formula is exact, transparent and needs no training data.",
    f"**Add automated consistency checks at data ingestion:** reject or flag records with PM2.5 > PM10 or NOₓ < NO₂ (here {pct(CON['PM2.5 greater than PM10'])} and {pct(CON['NOx smaller than NO2'])} of rows) and records whose AQI category disagrees with the AQI (here {pct(CON['AQI_Bucket differs from CPCB band of AQI'])}).",
    "**Report negative results and use significance safeguards:** compare every model with a naïve baseline, use held-out and chronological validation, and add a permutation test before claiming predictive skill.",
    "**Do not base decisions on a model that does not beat the mean:** if air-quality forecasts are needed now, use validated official forecasts or models trained on documented monitoring data.",
])
h2("17.2 Future Work")
para("With real data—for example multi-year CPCB station records with their missing values—the workflow of this report can be reused and extended: (i) handle missing readings with time-aware imputation; "
     "(ii) model seasonality explicitly (harmonic terms, holiday and crop-burning indicators); (iii) forecast the AQI 1–7 days ahead with lagged pollutants, meteorological forecasts and gradient boosting "
     "or sequence models; (iv) quantify prediction uncertainty with conformal or quantile methods; (v) compare the learned relationship with the official AQI formula, station by station; and "
     "(vi) deploy the validated pipeline behind an API with data-quality monitoring.")

h1("18. REFERENCES")
refs = [
    "Breiman, L. (2001). Random forests. *Machine Learning, 45*(1), 5–32.",
    "Central Pollution Control Board. (2014). *National Air Quality Index*. Ministry of Environment, Forest and Climate Change, Government of India, New Delhi.",
    "Friedman, J. H. (2001). Greedy function approximation: A gradient boosting machine. *The Annals of Statistics, 29*(5), 1189–1232.",
    "Harris, C. R., Millman, K. J., van der Walt, S. J., et al. (2020). Array programming with NumPy. *Nature, 585*, 357–362.",
    "Hastie, T., Tibshirani, R., & Friedman, J. (2009). *The Elements of Statistical Learning* (2nd ed.). Springer.",
    "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. *Computing in Science & Engineering, 9*(3), 90–95.",
    "India Data Research Academy. (2026). *P_8_city_day.csv* dataset and capstone project guide/template. IDRA learning platform (LMS), Study Material section.",
    "Kampa, M., & Castanas, E. (2008). Human health effects of air pollution. *Environmental Pollution, 151*(2), 362–367.",
    "Landrigan, P. J., Fuller, R., Acosta, N. J. R., et al. (2018). The Lancet Commission on pollution and health. *The Lancet, 391*(10119), 462–512.",
    "McKinney, W. (2010). Data structures for statistical computing in Python. *Proceedings of the 9th Python in Science Conference*, 51–56.",
    "Pedregosa, F., Varoquaux, G., Gramfort, A., et al. (2011). Scikit-learn: Machine learning in Python. *Journal of Machine Learning Research, 12*, 2825–2830.",
    "Virtanen, P., Gommers, R., Oliphant, T. E., et al. (2020). SciPy 1.0: Fundamental algorithms for scientific computing in Python. *Nature Methods, 17*, 261–272.",
    "Waskom, M. L. (2021). seaborn: Statistical data visualization. *Journal of Open Source Software, 6*(60), 3021.",
    "World Health Organization. (2021). *WHO global air quality guidelines: Particulate matter (PM2.5 and PM10), ozone, nitrogen dioxide, sulfur dioxide and carbon monoxide*. WHO. https://www.who.int/publications/i/item/9789240034228",
]
for r_ in refs:
    p = para(r_, align="left", after=4); p.paragraph_format.left_indent = Inches(0.35); p.paragraph_format.first_line_indent = Inches(-0.35)

# ======================================================================================================
# APPENDICES
# ======================================================================================================
h1("APPENDIX A. CODE", page_break=True)
para("The complete, executable workflow is provided as a Jupyter notebook (`notebooks/AQI_Prediction_Capstone.ipynb`) and as a script (`src/capstone_analysis.py`) in the project repository. "
     "The listings below reproduce the code of each stage exactly as executed.", size=10.5, align="left")
h2("A.1 Data Loading and Inspection"); code_box(cell_code("setup", "load"), 7)
h2("A.2 Data Cleaning"); code_box(cell_code("cleaning"), 7)
h2("A.3 Preprocessing"); code_box(cell_code("preprocessing"), 7)
h2("A.4 EDA and Visualization"); code_box(cell_code("eda_univariate", "eda_categorical", "eda_bivariate", "eda_correlation", "eda_other", "stats"), 7)
h2("A.5 Model Training, Evaluation and Positive Control"); code_box(cell_code("feature_table", "models", "ablation", "evaluation", "classification", "significance", "importance", "positive_control"), 7)

h1("APPENDIX B. ADDITIONAL FIGURES AND TABLES", page_break=True)
h2("B.1 IQR Outlier Screening")
rows = [[NICEP.get(c, c), f"{o[c]['lo']:.2f}", f"{o[c]['hi']:.2f}", str(o[c]["n"]), f"{R['desc'][c]['Min']:.2f}", f"{R['desc'][c]['Max']:.2f}"] for c in POLL + ["AQI"]]
table("outliers", ["Variable", "Lower fence", "Upper fence", "Outliers", "Observed min", "Observed max"], rows, [1.2, 1.05, 1.05, 0.9, 1.15, 1.2], "Tukey IQR Outlier Screening (no value lies beyond the fences)", align=["l"] + ["r"] * 5, size=9)
h2("B.2 AQI Statistics by City")
gcs = CLEAN.groupby("City")["AQI"].agg(["count", "mean", "std", "min", "max"])
rows = [[k, num(v["count"]), fmt(v["mean"], 2), fmt(v["std"], 2), fmt(v["min"], 1), fmt(v["max"], 1), f"± {fmt(R['city_stats'][k]['ci95'], 2)}"] for k, v in gcs.iterrows()]
table("citystat", ["City", "n", "Mean AQI", "Std. dev.", "Min", "Max", "95 % CI"], rows, [1.2, 0.7, 0.95, 0.95, 0.7, 0.75, 1.0], "AQI Summary Statistics by City", align=["l"] + ["r"] * 6, size=9.5)
figure("cityyear", "fig14_city_year_heatmap.png", 5.6, f"Mean AQI by city and year (all cells lie within {fmt(R['city_year_range'][0], 0)}–{fmt(R['city_year_range'][1], 0)}; there is no trend or city ranking)")
h2("B.3 CPCB Breakpoints Used for the Reference AQI")
bpt = [["PM2.5", "0, 30, 60, 90, 120, 250, 380"], ["PM10", "0, 50, 100, 250, 350, 430, 510"], ["NO2", "0, 40, 80, 180, 280, 400, 520"], ["O3", "0, 50, 100, 168, 208, 748, 1288"],
       ["CO (mg/m³)", "0, 1, 2, 10, 17, 34, 51"], ["SO2", "0, 40, 80, 380, 800, 1600, 2400"], ["NH3", "0, 200, 400, 800, 1200, 1800, 2400"]]
table("bp", ["Pollutant", "Concentration breakpoints (µg/m³)  ↔  sub-index 0, 50, 100, 200, 300, 400, 500"], bpt, [1.5, 5.0], "Breakpoints for the CPCB Sub-index (top band extended by the width of the preceding band; index capped at 500)", align=["l", "l"], size=9.5)
h2("B.4 Permutation Importance of All Features (Supplied AQI)")
rows = [[i["feature"], fmt(i["importance"], 4), fmt(i["std"], 4)] for i in imp]
table("imp", ["Feature", "Mean change in RMSE", "Std. dev. (5 repeats)"], rows, [2.4, 2.0, 1.9], f"Permutation Importance of the Final Model ({FN}) on the Test Set", align=["l", "r", "r"], size=9)

# ======================================================================================================
# TABLE OF CONTENTS (field with cached entries + page numbers)
# ======================================================================================================
def build_toc(anchor):
    entries = [(t, lvl) for lvl, t in HEADINGS if lvl == 1 and t not in ("DECLARATION", "ACKNOWLEDGEMENT", "ABSTRACT", "TABLE OF CONTENTS")]
    def title_case(t):
        m = re.match(r"^(\d+\.\s)?(.*)$", t); head, rest = m.group(1) or "", m.group(2)
        small = {"and", "of", "the", "for", "to", "in"}
        words = [w.lower() if (i and w.lower() in small) else w.capitalize() for i, w in enumerate(rest.split())]
        return head + " ".join(words)
    parent = anchor._p.getparent(); idx = parent.index(anchor._p)
    parent.remove(anchor._p)
    paras = []
    for k, (t, _) in enumerate(entries):
        p = doc.add_paragraph(style="Normal"); parent.remove(p._p)
        pf = p.paragraph_format; pf.space_after = Pt(5); pf.tab_stops.add_tab_stop(Inches(6.57), alignment=WD_TAB_ALIGNMENT.RIGHT, leader=WD_TAB_LEADER.DOTS)
        if k == 0:
            r = p.add_run(); f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin"); r._r.append(f1)
            r = p.add_run(); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = ' TOC \\o "1-1" \\h \\z \\u '; r._r.append(it)
            r = p.add_run(); f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate"); r._r.append(f2)
        p.add_run(title_case(t)); p.add_run("\t" + str(TOC_PAGES.get(t, "")))
        if k == len(entries) - 1:
            r = p.add_run(); f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end"); r._r.append(f3)
        paras.append(p)
    for k, p in enumerate(paras):
        parent.insert(idx + k, p._p)
    note = doc.add_paragraph(style="Normal"); parent.remove(note._p)
    add_runs(note, "*After editing in Microsoft Word, right-click the table above and choose “Update Field” to refresh page numbers.*", size=9, color="5A5A5A")
    parent.insert(idx + len(paras), note._p)
build_toc(TOC_ANCHOR)

out = ROOT / "report" / "Capstone_Report.docx"
doc.core_properties.title = "Predictive Analytics for Air Quality – IDRA Capstone Project"
doc.core_properties.author = STUDENT["name"]
doc.save(out)
json.dump([t for lvl, t in HEADINGS if lvl == 1], open(ROOT / "report" / "headings.json", "w"))
print("saved", out, "| figures:", FIG["n"], "| tables:", TAB["n"])
