"""
app.py — Foundation-to-Elite Academic Dashboard
=================================================
Customised for DASHBOARD_DATA_MF_FINAL.xlsx column patterns:
  NCERT: CT1_NCERT, CT2_NCERT, UT1_NCERT, ... , AVG NCERT %
  Foundation: CAT1_Foundation, CAT2_Foundation, ... , AVERAGE FOUNDATION%
  Class 11: CLASS 11 CAT-1, CLASS 11 RT-1, ...
  Class 12: CLASS 12 CAT-12, CLASS 12 FTSM-1, ...
  Final Exam: JEE MAIN -26

Run:  streamlit run app.py
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from scipy import stats
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import cross_val_score
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline
import io, re
from datetime import datetime

from docx import Document as DocxDocument
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# PAGE CONFIG
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
st.set_page_config(
    page_title="🎓 Foundation-to-Elite Dashboard",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap');
    .main-header {
        font-family: 'Poppins', sans-serif;
        font-size: 2.3rem; font-weight: 700; text-align: center;
        background: linear-gradient(135deg, #6366f1, #a855f7);
        -webkit-background-clip: text; -webkit-text-fill-color: transparent;
        padding: 0.5rem 0;
    }
    .sub-header {
        font-family: 'Poppins', sans-serif;
        font-size: 1.1rem; text-align: center; color: #64748b;
        margin-top: -10px; margin-bottom: 20px;
    }
    .metric-card {
        padding: 1.3rem; border-radius: 14px; text-align: center;
        box-shadow: 0 4px 20px rgba(0,0,0,0.08); transition: transform 0.2s;
    }
    .metric-card:hover { transform: translateY(-3px); }
    .metric-card h3 { margin:0; font-size:0.82rem; opacity:0.85; font-weight:500; }
    .metric-card h1 { margin:0.3rem 0 0; font-size:1.9rem; font-weight:700; }
    .section-divider {
        border: none; height: 2px; margin: 1.5rem 0;
        background: linear-gradient(to right, transparent, #e2e8f0, transparent);
    }
    div[data-testid="stSidebar"] { background: linear-gradient(180deg, #f8fafc, #eef2ff); }
</style>
""", unsafe_allow_html=True)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# TIER DEFINITIONS (JEE MAIN Percentile)
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
JEE_TIERS = [
    ("🟣 Exceptional", 99.9, 100.01),
    ("🔵 Elite",       99.5, 99.9),
    ("🟢 Strong",      98.0, 99.5),
    ("🟡 Competitive", 90.0, 98.0),
    ("🟠 Needs Focus",  0.0, 90.0),
]
NEET_TIERS = [
    ("🟣 Exceptional", 680, 721),
    ("🔵 Elite",       650, 680),
    ("🟢 Strong",      600, 650),
    ("🟡 Competitive", 500, 600),
    ("🟠 Needs Focus",   0, 500),
]
TIER_COLORS = {
    "🟣 Exceptional": "#7c3aed", "🔵 Elite": "#2563eb",
    "🟢 Strong": "#16a34a", "🟡 Competitive": "#ca8a04",
    "🟠 Needs Focus": "#ea580c",
}
TIER_ORDER = ["🟣 Exceptional", "🔵 Elite", "🟢 Strong", "🟡 Competitive", "🟠 Needs Focus"]

GRADIENT_PALETTES = [
    ("#667eea", "#764ba2"), ("#f093fb", "#f5576c"),
    ("#4facfe", "#00f2fe"), ("#43e97b", "#38f9d7"),
    ("#fa709a", "#fee140"), ("#a18cd1", "#fbc2eb"),
]


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# HELPER FUNCTIONS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
def metric_card(title, value, gradient_idx=0):
    c1, c2 = GRADIENT_PALETTES[gradient_idx % len(GRADIENT_PALETTES)]
    return f"""<div class="metric-card" style="background:linear-gradient(135deg,{c1},{c2});color:#fff;">
        <h3>{title}</h3><h1>{value}</h1></div>"""


def detect_columns(df):
    """
    Auto-detect column types using flexible keyword matching.
    Handles patterns like:
      NCERT: CT1_NCERT, TS3_NCERT, NCERT Test 1 %, etc.
      Foundation: CAT1_Foundation, Foundation Test 1 %, etc.
      Avg: AVG NCERT %, AVERAGE FOUNDATION%, Avg NCERT %, etc.
      Class 11: CLASS 11 CAT-1, CLASS 11 RT-1, Class 11 Test 1 %, etc.
      Class 12: CLASS 12 CAT-12, CLASS 12 FTSM-1, Class 12 Test 1 %, etc.
      Final: JEE MAIN, NEET score, Final Exam Score, etc.
    """
    det = dict(
        student_id=None, student_name=None, cls=None, batch=None, course=None,
        center=None, attendance=None,
        ncert_tests=[], avg_ncert=None,
        foundation_tests=[], avg_foundation=None,
        subject_cols=[], board_exam=None, cpa_score=None,
        class11_tests=[], class12_tests=[],
        final_exam=None,
    )

    for c in df.columns:
        lo = c.lower().strip()

        # Student ID
        if any(k in lo for k in ["student id", "student_id", "studentid", "roll no", "roll_no"]):
            det["student_id"] = c
        # Student Name
        elif any(k in lo for k in ["name of student", "student name", "student_name", "name"]):
            if det["student_name"] is None:
                det["student_name"] = c
        # Class
        elif lo in ("class", "grade", "standard"):
            det["cls"] = c
        # Batch
        elif lo in ("batch", "section", "division"):
            det["batch"] = c
        # Course
        elif any(k in lo for k in ["course", "stream", "track"]):
            det["course"] = c
        # Center
        elif any(k in lo for k in ["center", "centre", "branch", "location"]):
            det["center"] = c
        # Attendance
        elif "attendance" in lo:
            det["attendance"] = c

        # --- AVG NCERT (must check before individual NCERT tests) ---
        elif ("ncert" in lo) and ("avg" in lo or "average" in lo):
            det["avg_ncert"] = c
        # --- Individual NCERT tests (any col containing 'ncert' that isn't avg) ---
        elif "ncert" in lo and ("avg" not in lo and "average" not in lo):
            det["ncert_tests"].append(c)

        # --- AVG FOUNDATION ---
        elif ("foundation" in lo) and ("avg" in lo or "average" in lo):
            det["avg_foundation"] = c
        # --- Individual Foundation tests ---
        elif "foundation" in lo and ("avg" not in lo and "average" not in lo):
            det["foundation_tests"].append(c)

        # --- Class 11 tests ---
        elif "class 11" in lo or "class11" in lo:
            det["class11_tests"].append(c)
        # --- Class 12 tests (but NOT the final JEE/NEET col) ---
        elif ("class 12" in lo or "class12" in lo):
            det["class12_tests"].append(c)

        # --- Board Exam ---
        elif any(k in lo for k in ["board exam", "board %", "board_exam"]):
            det["board_exam"] = c
        # --- CPA ---
        elif any(k in lo for k in ["cpa", "competitive"]):
            det["cpa_score"] = c

        # --- Final Exam (JEE MAIN, NEET, Final Exam Score) ---
        elif any(k in lo for k in ["jee main", "jee_main", "neet score", "neet_score",
                                     "final exam", "final_exam", "final score"]):
            det["final_exam"] = c

        # --- Subject columns ---
        elif "avg" in lo and "%" in lo and any(
            s in lo for s in ["physics", "chemistry", "maths", "math", "biology", "bio"]
        ):
            det["subject_cols"].append(c)

    # Sort test columns by extracting the number from the name
    def sort_key(col_name):
        nums = re.findall(r'\d+', col_name)
        return int(nums[-1]) if nums else 0

    # For NCERT tests, preserve original order (they're already in test sequence)
    # For Class 11/12 tests, sort by the number suffix
    det["class11_tests"].sort(key=sort_key)
    det["class12_tests"].sort(key=sort_key)

    return det


def assign_tier(score, course_str):
    if pd.isna(score):
        return "Unknown"
    tiers = JEE_TIERS if "jee" in str(course_str).lower() else NEET_TIERS
    for name, lo, hi in tiers:
        if lo <= score < hi:
            return name
    return "🟠 Needs Focus"


def ensure_avg(df, col_name, test_cols):
    if col_name not in df.columns and test_cols:
        df[col_name] = df[test_cols].mean(axis=1).round(1)
    return df


def trend_slope(df, test_cols):
    if len(test_cols) < 2:
        return pd.Series(0.0, index=df.index)
    x = np.arange(len(test_cols))
    slopes = []
    for _, row in df[test_cols].iterrows():
        v = row.values.astype(float)
        mask = ~np.isnan(v)
        if mask.sum() >= 2:
            slopes.append(stats.linregress(x[mask], v[mask]).slope)
        else:
            slopes.append(0.0)
    return pd.Series(slopes, index=df.index)


def consistency(df, test_cols):
    if not test_cols:
        return pd.Series(0.5, index=df.index)
    mu = df[test_cols].mean(axis=1)
    sd = df[test_cols].std(axis=1)
    return (1 - sd / mu.replace(0, np.nan)).fillna(0.5).clip(0, 1)


def build_features(df, det):
    F = pd.DataFrame(index=df.index)
    if det["avg_ncert"] and det["avg_ncert"] in df.columns:
        F["Avg NCERT"] = df[det["avg_ncert"]]
    if det["avg_foundation"] and det["avg_foundation"] in df.columns:
        F["Avg Foundation"] = df[det["avg_foundation"]]
    if "Avg NCERT" in F and "Avg Foundation" in F:
        F["Foundation-NCERT Gap"] = F["Avg Foundation"] - F["Avg NCERT"]
    if len(det["ncert_tests"]) >= 2:
        F["NCERT Trend"] = trend_slope(df, det["ncert_tests"])
    if len(det["foundation_tests"]) >= 2:
        F["Foundation Trend"] = trend_slope(df, det["foundation_tests"])
    if det["foundation_tests"]:
        F["Consistency"] = consistency(df, det["foundation_tests"])
        F["Best Foundation"] = df[det["foundation_tests"]].max(axis=1)
        F["Worst Foundation"] = df[det["foundation_tests"]].min(axis=1)
    if det["ncert_tests"]:
        F["NCERT Consistency"] = consistency(df, det["ncert_tests"])
        F["Best NCERT"] = df[det["ncert_tests"]].max(axis=1)
        F["Worst NCERT"] = df[det["ncert_tests"]].min(axis=1)
    if det["board_exam"] and det["board_exam"] in df.columns:
        F["Board Exam"] = df[det["board_exam"]]
    if det["cpa_score"] and det["cpa_score"] in df.columns:
        F["CPA Score"] = df[det["cpa_score"]]
    if det["attendance"] and det["attendance"] in df.columns:
        F["Attendance"] = df[det["attendance"]]
    # Add class 11 average if available
    if det["class11_tests"]:
        F["Avg Class 11"] = df[det["class11_tests"]].mean(axis=1)
    if det["class12_tests"]:
        F["Avg Class 12"] = df[det["class12_tests"]].mean(axis=1)
    return F


def train_model(X, y):
    n = len(X)
    cv_folds = min(5, max(2, n // 5))
    pipe = Pipeline([("scaler", StandardScaler()),
                     ("lr", LogisticRegression(max_iter=2000, random_state=42, C=0.5))])
    cv = cross_val_score(pipe, X, y, cv=cv_folds, scoring="accuracy")
    pipe.fit(X, y)
    return pipe, cv


def predict_tier_from_potential(pi):
    if pi >= 90:
        return "🟣 Exceptional"
    elif pi >= 70:
        return "🔵 Elite"
    elif pi >= 50:
        return "🟢 Strong"
    elif pi >= 30:
        return "🟡 Competitive"
    else:
        return "🟠 Needs Focus"


def get_display_name(row, det):
    """Get display name: student name if available, else ID."""
    if det["student_name"] and det["student_name"] in row.index:
        name = row[det["student_name"]]
        if pd.notna(name) and str(name).strip():
            return str(name).strip()
    if det["student_id"] and det["student_id"] in row.index:
        return str(row[det["student_id"]])
    return "Unknown"


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# WORD REPORT
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
def set_cell_shading(cell, color_hex):
    shading = cell._element.get_or_add_tcPr()
    shd = shading.makeelement(qn('w:shd'), {
        qn('w:fill'): color_hex, qn('w:val'): 'clear', qn('w:color'): 'auto',
    })
    shading.append(shd)


def add_styled_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = str(h)
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.font.name = "Arial"
        set_cell_shading(cell, "4F46E5")
    for i, row_data in enumerate(rows):
        for j, val in enumerate(row_data):
            cell = table.rows[i + 1].cells[j]
            cell.text = str(val)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.size = Pt(9)
                    run.font.name = "Arial"
            if i % 2 == 0:
                set_cell_shading(cell, "EEF2FF")
    if col_widths:
        for j, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[j].width = Cm(w)
    return table


def generate_summary_report(df, det):
    doc = DocxDocument()
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # Title page
    for _ in range(4):
        doc.add_paragraph("")
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("FOUNDATION-TO-ELITE\nACADEMIC DASHBOARD")
    run.bold = True
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor(79, 70, 229)
    run.font.name = "Arial"

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = subtitle.add_run("Summary Report — All Trends & Predictions")
    r2.font.size = Pt(14)
    r2.font.color.rgb = RGBColor(100, 116, 139)
    r2.font.name = "Arial"

    dp = doc.add_paragraph()
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = dp.add_run(f"Generated: {datetime.now().strftime('%d %B %Y, %I:%M %p')}")
    r3.font.size = Pt(11)
    r3.font.color.rgb = RGBColor(100, 116, 139)
    r3.font.name = "Arial"

    mp = doc.add_paragraph()
    mp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r4 = mp.add_run(f"Total Students: {len(df)}")
    r4.font.size = Pt(12)
    r4.font.name = "Arial"
    r4.bold = True
    doc.add_page_break()

    def add_heading(text, level=1):
        h = doc.add_heading(text, level=level)
        for run in h.runs:
            run.font.color.rgb = RGBColor(79, 70, 229) if level == 1 else RGBColor(37, 99, 235)
            run.font.name = "Arial"

    def add_body(text):
        p = doc.add_paragraph(text)
        for run in p.runs:
            run.font.size = Pt(10)
            run.font.name = "Arial"

    total = len(df)

    # 1. Executive Summary
    add_heading("1. Executive Summary")
    rows_m = [["Total Students", str(total)]]
    if det["course"]:
        for course in df[det["course"]].unique():
            n = (df[det["course"]] == course).sum()
            rows_m.append([f"{course} Students", f"{n} ({n/total*100:.1f}%)"])
    if det["center"]:
        rows_m.append(["Number of Centres", str(df[det["center"]].nunique())])
    if det["attendance"] and det["attendance"] in df.columns:
        rows_m.append(["Avg Attendance", f"{df[det['attendance']].mean():.1f}%"])
    if det["avg_ncert"] and det["avg_ncert"] in df.columns:
        rows_m.append(["Avg NCERT Score", f"{df[det['avg_ncert']].mean():.1f}%"])
    if det["avg_foundation"] and det["avg_foundation"] in df.columns:
        rows_m.append(["Avg Foundation Score", f"{df[det['avg_foundation']].mean():.1f}%"])
    if det["final_exam"] and det["final_exam"] in df.columns:
        rows_m.append(["Avg Final Exam", f"{df[det['final_exam']].mean():.2f}"])
    add_styled_table(doc, ["Metric", "Value"], rows_m)
    doc.add_paragraph("")

    # 2. Tier Distribution
    if "Tier" in df.columns:
        add_heading("2. Tier Distribution")
        tier_data = []
        for tier in TIER_ORDER:
            c = (df["Tier"] == tier).sum()
            tier_data.append([tier, str(c), f"{c/total*100:.1f}%"])
        add_styled_table(doc, ["Tier", "Count", "Percentage"], tier_data)
        doc.add_paragraph("")
        top2 = sum(1 for t in df["Tier"] if t in ["🟣 Exceptional", "🔵 Elite"])
        add_body(f"Key Insight: {top2} students ({top2/total*100:.1f}%) are in the top 2 tiers.")

    # 3. Centre-wise
    if det["center"]:
        add_heading("3. Centre-wise Performance")
        c_headers = ["Centre", "Students"]
        c_agg = []
        if det["avg_ncert"] and det["avg_ncert"] in df.columns:
            c_agg.append(("Avg NCERT", det["avg_ncert"]))
            c_headers.append("Avg NCERT")
        if det["avg_foundation"] and det["avg_foundation"] in df.columns:
            c_agg.append(("Avg Foundation", det["avg_foundation"]))
            c_headers.append("Avg Foundation")
        if det["final_exam"] and det["final_exam"] in df.columns:
            c_agg.append(("Avg Final", det["final_exam"]))
            c_headers.append("Avg Final")

        c_rows = []
        for centre in sorted(df[det["center"]].unique()):
            cdf = df[df[det["center"]] == centre]
            row = [centre, str(len(cdf))]
            for _, col in c_agg:
                row.append(f"{cdf[col].mean():.1f}")
            c_rows.append(row)
        add_styled_table(doc, c_headers, c_rows)
        doc.add_paragraph("")

    # 4. Test Trends
    add_heading("4. Test Score Trends")
    for label, test_cols in [("NCERT", det["ncert_tests"]),
                              ("Foundation", det["foundation_tests"]),
                              ("Class 11", det["class11_tests"]),
                              ("Class 12", det["class12_tests"])]:
        if test_cols:
            add_heading(f"4.x {label} Tests ({len(test_cols)} tests)", level=2)
            trend_rows = []
            for tc in test_cols:
                if tc in df.columns:
                    vals = df[tc].dropna()
                    if len(vals) > 0:
                        trend_rows.append([tc, f"{vals.mean():.1f}", f"{vals.median():.1f}",
                                           f"{vals.std():.1f}", f"{vals.min():.1f}", f"{vals.max():.1f}"])
            if trend_rows:
                add_styled_table(doc, ["Test", "Mean", "Median", "Std", "Min", "Max"], trend_rows)
                doc.add_paragraph("")
            if len(test_cols) >= 2:
                first = df[test_cols[0]].mean()
                last = df[test_cols[-1]].mean()
                diff = last - first
                direction = "improving" if diff > 0 else "declining" if diff < 0 else "stable"
                add_body(f"Trend: {label} scores are {direction} "
                         f"(first: {first:.1f}, last: {last:.1f}, change: {diff:+.1f}).")

    # 5. Prediction
    if "Tier" in df.columns:
        add_heading("5. Predictive Analysis")
        features = build_features(df, det)
        df_temp = df.copy()
        df_temp["_elite"] = df_temp["Tier"].isin(["🟣 Exceptional", "🔵 Elite"]).astype(int)
        mdf = pd.concat([features, df_temp["_elite"]], axis=1).dropna()
        if len(mdf) >= 10 and mdf["_elite"].nunique() >= 2:
            X, y = mdf.drop(columns=["_elite"]), mdf["_elite"]
            pipe, cv = train_model(X, y)
            add_body(f"Model: Logistic Regression, {len(X)} students, {len(X.columns)} features, "
                     f"CV accuracy: {cv.mean():.1%} (±{cv.std():.1%}).")

            probs = pipe.predict_proba(X)[:, 1]
            pi_all = pd.Series((probs * 100).round(1), index=X.index)
            pred_tiers = pi_all.apply(predict_tier_from_potential)
            actual_tiers = df.loc[X.index, "Tier"]

            add_heading("5.1 Actual vs Predicted Tiers", level=2)
            comp_rows = []
            for tier in TIER_ORDER:
                a = (actual_tiers == tier).sum()
                p = (pred_tiers == tier).sum()
                d = p - a
                comp_rows.append([tier, str(a), str(p), f"+{d}" if d > 0 else str(d)])
            add_styled_table(doc, ["Tier", "Actual", "Predicted", "Diff"], comp_rows)
            doc.add_paragraph("")

            add_heading("5.2 All Students Ranked", level=2)
            all_rows = []
            for idx in pi_all.sort_values(ascending=False).index:
                sid = str(df.loc[idx, det["student_id"]]) if det["student_id"] else str(idx)
                sname = str(df.loc[idx, det["student_name"]]) if det["student_name"] else ""
                all_rows.append([sid, sname, f"{pi_all[idx]:.1f}",
                                 str(actual_tiers[idx]), str(pred_tiers[idx])])
            add_styled_table(doc, ["ID", "Name", "Potential Index", "Actual Tier", "Predicted Tier"],
                             all_rows)
            doc.add_paragraph("")

    # 6. Key Insights
    add_heading("6. Key Insights & Recommendations")
    insights = []
    if det["attendance"] and det["avg_ncert"] and det["attendance"] in df.columns and det["avg_ncert"] in df.columns:
        corr = df[det["attendance"]].corr(df[det["avg_ncert"]])
        insights.append(f"Attendance-NCERT Correlation: {corr:.2f}. "
                        f"{'Attendance strongly predicts NCERT performance.' if corr > 0.4 else 'Attendance alone is not a strong predictor.'}")
    if "Tier" in df.columns:
        nf = (df["Tier"] == "🟠 Needs Focus").sum()
        if nf > 0:
            insights.append(f"{nf} students ({nf/total*100:.1f}%) are in 'Needs Focus' tier — "
                            "these students require immediate targeted intervention.")
        comp = (df["Tier"] == "🟡 Competitive").sum()
        if comp > 0:
            insights.append(f"{comp} students in 'Competitive' tier are closest to breaking into "
                            "'Strong' — focus resources here for maximum ROI.")
    for i, ins in enumerate(insights, 1):
        p = doc.add_paragraph()
        r = p.add_run(f"{i}. ")
        r.bold = True
        r.font.size = Pt(10)
        r.font.name = "Arial"
        r2 = p.add_run(ins)
        r2.font.size = Pt(10)
        r2.font.name = "Arial"

    doc.add_paragraph("")
    ft = doc.add_paragraph()
    ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = ft.add_run("— End of Report —")
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(148, 163, 184)
    r.italic = True
    r.font.name = "Arial"

    return doc


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# SIDEBAR
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
with st.sidebar:
    st.markdown("## 🎓 Academic Dashboard")
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    uploaded = st.file_uploader("📂 Upload Student Data", type=["xlsx", "csv"],
                                help="Upload .xlsx or .csv with student scores")
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    page = st.radio("📍 Navigate to", [
        "🏠 Overview",
        "🏫 Centre-wise Analytics",
        "📚 Course-wise Analytics",
        "📊 Tier Analysis",
        "📈 Test Trends",
        "📖 Subject Breakdown",
        "🔬 Student Deep Dive",
        "🔮 Predictor Engine",
        "🎯 What-If Simulator",
        "📄 Summary Report",
    ])
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    st.caption("Built with ❤️ using Streamlit & Plotly")


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# DATA LOADING & PREP
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
@st.cache_data
def load(file):
    if file.name.endswith(".csv"):
        df = pd.read_csv(file)
    else:
        df = pd.read_excel(file, engine="openpyxl")
    # Strip whitespace from column names
    df.columns = df.columns.str.strip()
    return df


if uploaded is None:
    st.markdown('<div class="main-header">🎓 Foundation-to-Elite Academic Dashboard</div>',
                unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Upload your student data to unlock 10 powerful analytics pages</div>',
                unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    c1, c2, c3 = st.columns(3)
    with c1:
        st.info("**Step 1** — Upload your `.xlsx` or `.csv` file using the sidebar uploader.")
    with c2:
        st.info("**Step 2** — The dashboard auto-detects your columns via keyword matching.")
    with c3:
        st.info("**Step 3** — Explore analytics, predictions, and download a Word report!")

    st.warning("👈 Upload your data file in the sidebar to get started!")
    st.stop()

df = load(uploaded)
det = detect_columns(df)

# Auto-compute averages if missing
if det["avg_ncert"] is None and det["ncert_tests"]:
    det["avg_ncert"] = "AVG NCERT %"
    df = ensure_avg(df, "AVG NCERT %", det["ncert_tests"])
if det["avg_foundation"] is None and det["foundation_tests"]:
    det["avg_foundation"] = "AVERAGE FOUNDATION%"
    df = ensure_avg(df, "AVERAGE FOUNDATION%", det["foundation_tests"])

# Assign tiers
if det["final_exam"] and det["final_exam"] in df.columns:
    if det["course"]:
        df["Tier"] = df.apply(lambda r: assign_tier(r[det["final_exam"]], r[det["course"]]), axis=1)
    else:
        df["Tier"] = df[det["final_exam"]].apply(lambda s: assign_tier(s, "JEE"))

# Sidebar detection info
with st.sidebar.expander("🔍 Detected Columns"):
    st.write(f"**Student ID:** {det['student_id']}")
    st.write(f"**Student Name:** {det['student_name']}")
    st.write(f"**Course:** {det['course']}")
    st.write(f"**Center:** {det['center']}")
    st.write(f"**NCERT Tests:** {len(det['ncert_tests'])} found")
    st.write(f"**Foundation Tests:** {len(det['foundation_tests'])} found")
    st.write(f"**Class 11 Tests:** {len(det['class11_tests'])} found")
    st.write(f"**Class 12 Tests:** {len(det['class12_tests'])} found")
    st.write(f"**Subjects:** {len(det['subject_cols'])} found")
    st.write(f"**Final Exam:** {det['final_exam']}")


# ██████████████████████████████████████████████
#  PAGE: OVERVIEW
# ██████████████████████████████████████████████
if page == "🏠 Overview":
    st.markdown('<div class="main-header">🏠 Overview</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    cols = st.columns(5)
    metrics = [
        ("Total Students", len(df), 0),
        ("Centres", df[det["center"]].nunique() if det["center"] else "N/A", 1),
        ("Batches", df[det["batch"]].nunique() if det["batch"] else "N/A", 2),
        ("Avg Attendance",
         f"{df[det['attendance']].mean():.1f}%" if det["attendance"] and det["attendance"] in df.columns else "N/A", 3),
        ("Avg Final Score",
         f"{df[det['final_exam']].mean():.1f}" if det["final_exam"] and det["final_exam"] in df.columns else "N/A", 4),
    ]
    for col, (title, val, gi) in zip(cols, metrics):
        col.markdown(metric_card(title, val, gi), unsafe_allow_html=True)
    st.markdown("")

    if "Tier" in df.columns:
        ca, cb = st.columns(2)
        tier_cts = df["Tier"].value_counts().reindex(TIER_ORDER).dropna()
        with ca:
            st.subheader("📊 Tier Distribution")
            fig = px.bar(x=tier_cts.index, y=tier_cts.values, color=tier_cts.index,
                         color_discrete_map=TIER_COLORS, labels={"x": "Tier", "y": "Count"})
            fig.update_layout(showlegend=False, height=370, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)
        with cb:
            st.subheader("🥧 Tier Split")
            fig = px.pie(values=tier_cts.values, names=tier_cts.index, hole=0.45,
                         color=tier_cts.index, color_discrete_map=TIER_COLORS)
            fig.update_layout(height=370, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)

    st.subheader("📈 Score Distributions")
    dist_cols = [c for c in [det["avg_ncert"], det["avg_foundation"], det["final_exam"]]
                 if c and c in df.columns]
    if dist_cols:
        fig = make_subplots(rows=1, cols=len(dist_cols), subplot_titles=dist_cols)
        palette = ["#6366f1", "#ec4899", "#10b981"]
        for i, col in enumerate(dist_cols, 1):
            fig.add_trace(go.Histogram(x=df[col].dropna(), nbinsx=15, name=col,
                                       marker_color=palette[i-1]), row=1, col=i)
        fig.update_layout(height=350, showlegend=False, margin=dict(t=40))
        st.plotly_chart(fig, use_container_width=True)

    with st.expander("📋 Data Summary Statistics"):
        st.dataframe(df.select_dtypes(include=[np.number]).describe().round(2),
                     use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: CENTRE-WISE ANALYTICS
# ██████████████████████████████████████████████
elif page == "🏫 Centre-wise Analytics":
    st.markdown('<div class="main-header">🏫 Centre-wise Analytics</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if not det["center"]:
        st.warning("No 'Center' column detected."); st.stop()
    cc = det["center"]

    st.subheader("📋 Centre Performance Summary")
    agg = {"_count": (cc, "size")}
    for label, col in [("NCERT", det["avg_ncert"]), ("Foundation", det["avg_foundation"]),
                       ("Final", det["final_exam"]), ("Attendance", det["attendance"])]:
        if col and col in df.columns:
            agg[f"Avg {label}"] = (col, "mean")
    summary = df.groupby(cc).agg(**agg).round(1).rename(columns={"_count": "Students"})
    st.dataframe(summary, use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        if det["avg_ncert"] and det["avg_ncert"] in df.columns:
            st.subheader("NCERT Scores by Centre")
            fig = px.box(df, x=cc, y=det["avg_ncert"], color=cc,
                         color_discrete_sequence=px.colors.qualitative.Set2)
            fig.update_layout(showlegend=False, height=400, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)
    with c2:
        if det["avg_foundation"] and det["avg_foundation"] in df.columns:
            st.subheader("Foundation Scores by Centre")
            fig = px.box(df, x=cc, y=det["avg_foundation"], color=cc,
                         color_discrete_sequence=px.colors.qualitative.Set2)
            fig.update_layout(showlegend=False, height=400, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)

    if "Tier" in df.columns:
        st.subheader("🏷️ Tier Breakdown by Centre")
        ct = pd.crosstab(df[cc], df["Tier"]).reindex(columns=TIER_ORDER, fill_value=0)
        fig = px.bar(ct, barmode="stack", color_discrete_map=TIER_COLORS)
        fig.update_layout(height=400, xaxis_title="Centre", yaxis_title="Students", margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)

    if det["attendance"] and det["attendance"] in df.columns:
        st.subheader("📅 Attendance by Centre")
        fig = px.violin(df, x=cc, y=det["attendance"], color=cc, box=True, points="all")
        fig.update_layout(showlegend=False, height=400, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: COURSE-WISE ANALYTICS
# ██████████████████████████████████████████████
elif page == "📚 Course-wise Analytics":
    st.markdown('<div class="main-header">📚 Course-wise Analytics</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if not det["course"]:
        st.warning("No 'Course' column detected."); st.stop()

    crs = det["course"]
    courses = df[crs].unique()

    if len(courses) <= 1:
        st.info(f"All students are in **{courses[0]}** course. Showing batch-wise comparison instead.")
        if det["batch"]:
            comp = [c for c in [det["avg_ncert"], det["avg_foundation"], det["final_exam"], det["attendance"]]
                    if c and c in df.columns]
            if comp:
                st.subheader("📊 Batch-wise Comparison")
                st.dataframe(df.groupby(det["batch"])[comp].mean().round(1), use_container_width=True)

            if det["final_exam"] and det["final_exam"] in df.columns:
                st.subheader("🎻 Final Exam Score by Batch")
                fig = px.box(df, x=det["batch"], y=det["final_exam"], color=det["batch"],
                             points="all")
                fig.update_layout(height=450, showlegend=False, margin=dict(t=10),
                                  xaxis=dict(tickangle=45))
                st.plotly_chart(fig, use_container_width=True)

            if "Tier" in df.columns:
                st.subheader("🏷️ Tier × Batch Cross-Tab")
                st.dataframe(pd.crosstab(df[det["batch"]], df["Tier"], margins=True),
                             use_container_width=True)
    else:
        comp = [c for c in [det["avg_ncert"], det["avg_foundation"], det["attendance"]]
                if c and c in df.columns]
        if comp:
            st.subheader("📊 Course Comparison")
            st.dataframe(df.groupby(crs)[comp].mean().round(1), use_container_width=True)
        for sc in comp:
            st.subheader(f"📈 {sc} by Course")
            fig = px.histogram(df, x=sc, color=crs, barmode="overlay", opacity=0.65, nbins=20)
            fig.update_layout(height=350, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)
        if "Tier" in df.columns:
            st.subheader("🏷️ Tier × Course Cross-Tab")
            st.dataframe(pd.crosstab(df["Tier"], df[crs], margins=True), use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: TIER ANALYSIS
# ██████████████████████████████████████████████
elif page == "📊 Tier Analysis":
    st.markdown('<div class="main-header">📊 Tier Analysis</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if "Tier" not in df.columns:
        st.warning("Tier assignment requires a Final Exam Score column."); st.stop()

    st.subheader("📋 Tier Frequency Table")
    freq = df["Tier"].value_counts().reindex(TIER_ORDER).fillna(0).astype(int)
    pct = (freq / freq.sum() * 100).round(1)
    st.dataframe(pd.DataFrame({"Count": freq, "Percentage %": pct}), use_container_width=True)

    if det["center"]:
        st.subheader("🗺️ Tier × Centre Heatmap")
        ct = pd.crosstab(df[det["center"]], df["Tier"]).reindex(columns=TIER_ORDER, fill_value=0)
        fig = px.imshow(ct, text_auto=True, aspect="auto", color_continuous_scale="Purples")
        fig.update_layout(height=400, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)

    if det["batch"]:
        st.subheader("📋 Tier × Batch Cross-Tab")
        st.dataframe(
            pd.crosstab(df[det["batch"]], df["Tier"]).reindex(columns=TIER_ORDER, fill_value=0),
            use_container_width=True)

    st.subheader("📊 Average Scores by Tier")
    score_pairs = [(det["avg_ncert"], "Avg NCERT"), (det["avg_foundation"], "Avg Foundation"),
                   (det["attendance"], "Attendance"), (det["final_exam"], "Final Exam")]
    score_pairs = [(c, l) for c, l in score_pairs if c and c in df.columns]
    if score_pairs:
        tier_avgs = df.groupby("Tier")[[c for c, _ in score_pairs]].mean().round(1)
        tier_avgs = tier_avgs.reindex(TIER_ORDER).dropna(how="all")
        tier_avgs.columns = [l for _, l in score_pairs]
        fig = go.Figure()
        pal = ["#6366f1", "#ec4899", "#10b981", "#f59e0b"]
        for i, label in enumerate(tier_avgs.columns):
            fig.add_trace(go.Bar(name=label, x=tier_avgs.index, y=tier_avgs[label],
                                 marker_color=pal[i % len(pal)]))
        fig.update_layout(barmode="group", height=420, yaxis_title="Score", margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: TEST TRENDS
# ██████████████████████████████████████████████
elif page == "📈 Test Trends":
    st.markdown('<div class="main-header">📈 Test Distribution & Trends</div>',
                unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    available_types = []
    if det["ncert_tests"]: available_types.append("NCERT Tests")
    if det["foundation_tests"]: available_types.append("Foundation Tests")
    if det["class11_tests"]: available_types.append("Class 11 Tests")
    if det["class12_tests"]: available_types.append("Class 12 Tests")

    if not available_types:
        st.warning("No test columns detected."); st.stop()

    ttype = st.selectbox("Select Test Type", available_types)
    tmap = {"NCERT Tests": det["ncert_tests"], "Foundation Tests": det["foundation_tests"],
            "Class 11 Tests": det["class11_tests"], "Class 12 Tests": det["class12_tests"]}
    tcols = tmap[ttype]

    chart = st.radio("Chart Style", ["Box Plot", "Violin Plot", "Histogram"], horizontal=True)

    st.subheader(f"📦 {ttype} — {chart}")
    melted = df[tcols].melt(var_name="Test", value_name="Score")
    if chart == "Box Plot":
        fig = px.box(melted, x="Test", y="Score", color="Test")
    elif chart == "Violin Plot":
        fig = px.violin(melted, x="Test", y="Score", color="Test", box=True)
    else:
        fig = px.histogram(melted, x="Score", color="Test", barmode="overlay", opacity=0.6, nbins=20)
    fig.update_layout(showlegend=False, height=450, margin=dict(t=10),
                      xaxis=dict(tickangle=45))
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("📈 Cohort Average Trend")
    avgs = df[tcols].mean()
    fig = px.line(x=avgs.index, y=avgs.values, markers=True,
                  labels={"x": "Test", "y": "Avg Score"})
    fig.update_traces(line=dict(width=3, color="#6366f1"), marker=dict(size=10))
    fig.update_layout(height=380, margin=dict(t=10), xaxis=dict(tickangle=45))
    st.plotly_chart(fig, use_container_width=True)

    if "Tier" in df.columns:
        st.subheader("📈 Trend by Tier")
        fig = go.Figure()
        for tier in TIER_ORDER:
            sub = df[df["Tier"] == tier]
            if len(sub) > 0:
                fig.add_trace(go.Scatter(
                    x=sub[tcols].mean().index, y=sub[tcols].mean().values,
                    mode="lines+markers", name=tier,
                    line=dict(color=TIER_COLORS.get(tier, "#888"), width=2)))
        fig.update_layout(height=420, yaxis_title="Avg Score", margin=dict(t=10),
                          xaxis=dict(tickangle=45))
        st.plotly_chart(fig, use_container_width=True)

    if (det["attendance"] and det["avg_ncert"] and
            det["attendance"] in df.columns and det["avg_ncert"] in df.columns):
        st.subheader("🎯 Attendance vs NCERT Score")
        fig = px.scatter(df, x=det["attendance"], y=det["avg_ncert"],
                         color="Tier" if "Tier" in df.columns else None,
                         color_discrete_map=TIER_COLORS,
                         trendline="ols", opacity=0.7,
                         hover_data=[det["student_name"]] if det["student_name"] else None)
        fig.update_layout(height=420, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: SUBJECT BREAKDOWN
# ██████████████████████████████████████████████
elif page == "📖 Subject Breakdown":
    st.markdown('<div class="main-header">📖 Subject-wise Breakdown</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if not det["subject_cols"]:
        st.info("No subject-level columns (e.g., 'Physics Avg %') detected in your data.")
        st.markdown("Your dataset contains **test-level** data instead. "
                    "Please visit the **📈 Test Trends** page for detailed test-by-test analysis.")

        # Show overall averages as alternative
        st.subheader("📊 Overall Test Category Averages")
        cat_data = {}
        if det["avg_ncert"] and det["avg_ncert"] in df.columns:
            cat_data["NCERT"] = df[det["avg_ncert"]].mean()
        if det["avg_foundation"] and det["avg_foundation"] in df.columns:
            cat_data["Foundation"] = df[det["avg_foundation"]].mean()
        if det["class11_tests"]:
            cat_data["Class 11"] = df[det["class11_tests"]].mean().mean()
        if det["class12_tests"]:
            cat_data["Class 12"] = df[det["class12_tests"]].mean().mean()
        if det["final_exam"] and det["final_exam"] in df.columns:
            cat_data["Final Exam"] = df[det["final_exam"]].mean()

        if cat_data:
            fig = px.bar(x=list(cat_data.keys()), y=list(cat_data.values()),
                         labels={"x": "Test Category", "y": "Avg Score"},
                         color=list(cat_data.values()), color_continuous_scale="Viridis")
            fig.update_layout(height=400, coloraxis_showscale=False, margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)
    else:
        scols = det["subject_cols"]
        st.subheader("📊 Average Score by Subject")
        savg = df[scols].mean().sort_values()
        fig = px.bar(x=savg.values, y=savg.index, orientation="h",
                     color=savg.values, color_continuous_scale="Viridis")
        fig.update_layout(height=350, coloraxis_showscale=False, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: STUDENT DEEP DIVE
# ██████████████████████████████████████████████
elif page == "🔬 Student Deep Dive":
    st.markdown('<div class="main-header">🔬 Student Deep Dive</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    id_col = det["student_id"] or det["student_name"]
    if not id_col:
        st.warning("No Student ID or Name column detected."); st.stop()

    # Build selection with Name + ID
    if det["student_name"] and det["student_id"]:
        display_map = {}
        for _, row in df.iterrows():
            label = f"{row[det['student_name']]} ({row[det['student_id']]})"
            display_map[label] = row.name
        chosen_label = st.selectbox("🔎 Select Student", sorted(display_map.keys()))
        stu = df.loc[display_map[chosen_label]]
    else:
        chosen = st.selectbox("🔎 Select Student", sorted(df[id_col].astype(str).unique()))
        stu = df[df[id_col].astype(str) == chosen].iloc[0]

    # Profile card
    student_name = stu.get(det["student_name"], "N/A") if det["student_name"] else "N/A"
    st.subheader(f"👤 {student_name}")
    p1, p2, p3, p4, p5 = st.columns(5)
    p1.metric("ID", str(stu.get(det["student_id"], "N/A")) if det["student_id"] else "N/A")
    p2.metric("Batch", stu.get(det["batch"], "N/A") if det["batch"] else "N/A")
    p3.metric("Centre", stu.get(det["center"], "N/A") if det["center"] else "N/A")
    p4.metric("Final Score", f"{stu.get(det['final_exam'], 'N/A')}" if det["final_exam"] else "N/A")
    p5.metric("Tier", stu.get("Tier", "N/A"))

    # Full test trajectory
    all_tests = det["ncert_tests"] + det["foundation_tests"] + det["class11_tests"] + det["class12_tests"]
    if all_tests:
        st.subheader("📈 Full Test Trajectory")
        scores = stu[all_tests].values.astype(float)
        color_map = {**{c: "#6366f1" for c in det["ncert_tests"]},
                     **{c: "#ec4899" for c in det["foundation_tests"]},
                     **{c: "#10b981" for c in det["class11_tests"]},
                     **{c: "#f59e0b" for c in det["class12_tests"]}}
        colors = [color_map.get(c, "#888") for c in all_tests]

        fig = go.Figure()
        fig.add_trace(go.Scatter(x=all_tests, y=scores, mode="lines",
                                 line=dict(color="#cbd5e1", width=1.5), showlegend=False))
        fig.add_trace(go.Scatter(x=all_tests, y=scores, mode="markers",
                                 marker=dict(color=colors, size=9,
                                             line=dict(width=1, color="white")),
                                 showlegend=False))
        fig.update_layout(height=450, yaxis_title="Score %",
                          xaxis=dict(tickangle=60, tickfont=dict(size=8)),
                          margin=dict(t=10, b=120))
        st.plotly_chart(fig, use_container_width=True)
        st.markdown("🟣 NCERT &nbsp;&nbsp; 🩷 Foundation &nbsp;&nbsp; 🟢 Class 11 &nbsp;&nbsp; 🟡 Class 12")

    # Percentile rank
    st.subheader("📊 Percentile Rank within Cohort")
    rank_cols = [c for c in [det["avg_ncert"], det["avg_foundation"], det["final_exam"]]
                 if c and c in df.columns]
    if rank_cols:
        pctiles = {}
        for col in rank_cols:
            v = stu[col]
            if not pd.isna(v):
                pctiles[col] = round((df[col] < v).mean() * 100, 1)
        if pctiles:
            fig = px.bar(x=list(pctiles.keys()), y=list(pctiles.values()),
                         labels={"x": "Metric", "y": "Percentile"},
                         color=list(pctiles.values()), color_continuous_scale="Emrld")
            fig.update_layout(height=350, coloraxis_showscale=False,
                              yaxis=dict(range=[0, 100]), margin=dict(t=10))
            st.plotly_chart(fig, use_container_width=True)

    # Key stats
    st.subheader("📋 Key Stats")
    stats_data = {}
    if det["attendance"] and det["attendance"] in df.columns:
        stats_data["Attendance %"] = stu[det["attendance"]]
    if det["avg_ncert"] and det["avg_ncert"] in df.columns:
        stats_data["Avg NCERT"] = stu[det["avg_ncert"]]
    if det["avg_foundation"] and det["avg_foundation"] in df.columns:
        stats_data["Avg Foundation"] = stu[det["avg_foundation"]]
    if det["final_exam"] and det["final_exam"] in df.columns:
        stats_data["Final Exam"] = stu[det["final_exam"]]
    if stats_data:
        st.dataframe(pd.DataFrame(stats_data, index=["Value"]).T, use_container_width=True)


# ██████████████████████████████████████████████
#  PAGE: PREDICTOR ENGINE
# ██████████████████████████████████████████████
elif page == "🔮 Predictor Engine":
    st.markdown('<div class="main-header">🔮 Predictor Engine</div>', unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if "Tier" not in df.columns:
        st.warning("Predictor requires Final Exam Score."); st.stop()

    features = build_features(df, det)
    df["_elite"] = df["Tier"].isin(["🟣 Exceptional", "🔵 Elite"]).astype(int)
    mdf = pd.concat([features, df["_elite"]], axis=1).dropna()

    if len(mdf) < 10:
        st.warning(f"Need at least 10 students with complete data (found {len(mdf)})."); st.stop()
    if mdf["_elite"].nunique() < 2:
        st.warning("Need both Elite and non-Elite students."); st.stop()

    X, y = mdf.drop(columns=["_elite"]), mdf["_elite"]
    pipe, cv = train_model(X, y)

    st.subheader("🎯 Model Performance")
    m1, m2, m3 = st.columns(3)
    m1.markdown(metric_card("CV Accuracy", f"{cv.mean():.1%}", 0), unsafe_allow_html=True)
    m2.markdown(metric_card("Std Dev", f"±{cv.std():.1%}", 1), unsafe_allow_html=True)
    m3.markdown(metric_card("Features", len(X.columns), 2), unsafe_allow_html=True)
    st.markdown("")

    # Batch Tier Prediction Table
    st.subheader("🏆 Predicted Tier Distribution — How Many Students in Each Tier?")
    probs = pipe.predict_proba(X)[:, 1]
    pi_all = pd.Series((probs * 100).round(1), index=X.index)
    pred_tiers_all = pi_all.apply(predict_tier_from_potential)
    actual_tiers = df.loc[X.index, "Tier"]

    pred_summary = []
    for tier in TIER_ORDER:
        a_n = (actual_tiers == tier).sum()
        p_n = (pred_tiers_all == tier).sum()
        diff = p_n - a_n
        pred_summary.append({
            "Tier": tier, "Actual Count": a_n, "Actual %": f"{a_n/len(actual_tiers)*100:.1f}%",
            "Predicted Count": p_n, "Predicted %": f"{p_n/len(pred_tiers_all)*100:.1f}%",
            "Difference": f"+{diff}" if diff > 0 else str(diff),
        })
    st.dataframe(pd.DataFrame(pred_summary), use_container_width=True, hide_index=True)

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("📊 Actual Tiers")
        act_cts = actual_tiers.value_counts().reindex(TIER_ORDER).fillna(0)
        fig = px.bar(x=act_cts.index, y=act_cts.values, color=act_cts.index,
                     color_discrete_map=TIER_COLORS)
        fig.update_layout(showlegend=False, height=350, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)
    with c2:
        st.subheader("📊 Predicted Tiers")
        prd_cts = pred_tiers_all.value_counts().reindex(TIER_ORDER).fillna(0)
        fig = px.bar(x=prd_cts.index, y=prd_cts.values, color=prd_cts.index,
                     color_discrete_map=TIER_COLORS)
        fig.update_layout(showlegend=False, height=350, margin=dict(t=10))
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    # Feature importance
    st.subheader("📊 Feature Importance")
    coefs = np.abs(pipe.named_steps["lr"].coef_[0])
    fi = pd.Series(coefs, index=X.columns).sort_values()
    fig = px.bar(x=fi.values, y=fi.index, orientation="h",
                 color=fi.values, color_continuous_scale="Purples")
    fig.update_layout(height=420, coloraxis_showscale=False, margin=dict(t=10))
    st.plotly_chart(fig, use_container_width=True)

    # Correlation
    st.subheader("🔥 Feature Correlation Heatmap")
    fig = px.imshow(X.corr().round(2), text_auto=True, aspect="auto",
                    color_continuous_scale="RdBu_r", zmin=-1, zmax=1)
    fig.update_layout(height=500, margin=dict(t=10))
    st.plotly_chart(fig, use_container_width=True)

    # ALL students ranked
    st.subheader("🏆 All Students Ranked by Potential Index")
    ranks = pd.DataFrame(index=X.index)
    if det["student_name"]:
        ranks["Name"] = df.loc[X.index, det["student_name"]].values
    if det["student_id"]:
        ranks["ID"] = df.loc[X.index, det["student_id"]].values
    ranks["Potential Index"] = (probs * 100).round(1)
    ranks["Actual Tier"] = actual_tiers.values
    ranks["Predicted Tier"] = pred_tiers_all.values
    ranks = ranks.sort_values("Potential Index", ascending=False)
    st.dataframe(ranks.reset_index(drop=True), use_container_width=True)

    buf = io.StringIO()
    ranks.to_csv(buf, index=False)
    st.download_button("📥 Download Rankings CSV", buf.getvalue(), "student_rankings.csv", "text/csv")


# ██████████████████████████████████████████████
#  PAGE: WHAT-IF SIMULATOR
# ██████████████████████████████████████████████
elif page == "🎯 What-If Simulator":
    st.markdown('<div class="main-header">🎯 What-If Simulator</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Adjust parameters and see real-time tier predictions</div>',
                unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    if "Tier" not in df.columns:
        st.warning("Simulator requires Final Exam Score."); st.stop()

    features = build_features(df, det)
    df["_elite"] = df["Tier"].isin(["🟣 Exceptional", "🔵 Elite"]).astype(int)
    mdf = pd.concat([features, df["_elite"]], axis=1).dropna()

    if len(mdf) < 10 or mdf["_elite"].nunique() < 2:
        st.warning("Insufficient data for model."); st.stop()

    X, y = mdf.drop(columns=["_elite"]), mdf["_elite"]
    pipe, _ = train_model(X, y)

    # Pre-fill from student
    prefill = None
    if det["student_name"] and det["student_id"]:
        with st.expander("📋 Pre-fill from existing student (optional)"):
            options = ["— None —"]
            name_to_idx = {}
            for idx, row in df.iterrows():
                label = f"{row[det['student_name']]} ({row[det['student_id']]})"
                options.append(label)
                name_to_idx[label] = idx
            pfid = st.selectbox("Pick a student", options)
            if pfid != "— None —" and name_to_idx.get(pfid) in X.index:
                prefill = X.loc[name_to_idx[pfid]]

    st.markdown("### 🎛️ Adjust Student Parameters")
    sliders = {}
    feat_names = X.columns.tolist()
    for i in range(0, len(feat_names), 2):
        cols = st.columns(2)
        for j, col in enumerate(cols):
            idx = i + j
            if idx < len(feat_names):
                f = feat_names[idx]
                fmin, fmax = float(X[f].min()), float(X[f].max())
                fval = float(prefill[f]) if prefill is not None else float(X[f].mean())
                step = max((fmax - fmin) / 100, 0.01)
                with col:
                    sliders[f] = st.slider(f, fmin, fmax, fval, step)

    inp = np.array([[sliders[f] for f in feat_names]])
    prob = pipe.predict_proba(inp)[0][1]
    pi = prob * 100
    predicted_tier = predict_tier_from_potential(pi)

    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    # Predicted tier banner
    tier_color = TIER_COLORS.get(predicted_tier, "#333")
    st.markdown(f"""
    <div style="text-align:center; padding:1.5rem; border-radius:14px;
                background:linear-gradient(135deg, {tier_color}22, {tier_color}44);
                border:2px solid {tier_color}; margin:1rem 0;">
        <h3 style="margin:0; color:{tier_color};">PREDICTED TIER</h3>
        <h1 style="margin:0.3rem 0; font-size:2.5rem; color:{tier_color};">{predicted_tier}</h1>
        <p style="margin:0; font-size:1.1rem; color:#64748b;">Potential Index: <b>{pi:.1f}</b> / 100
        &nbsp;|&nbsp; Elite Probability: <b>{prob:.2%}</b></p>
    </div>
    """, unsafe_allow_html=True)

    # Gauge + interpretation
    g1, g2 = st.columns([2, 1])
    with g1:
        fig = go.Figure(go.Indicator(
            mode="gauge+number", value=pi,
            number={"suffix": "%", "font": {"size": 48}},
            title={"text": "Potential Index", "font": {"size": 16}},
            gauge={
                "axis": {"range": [0, 100]},
                "bar": {"color": tier_color},
                "steps": [
                    {"range": [0, 30], "color": "#fee2e2"},
                    {"range": [30, 50], "color": "#fef3c7"},
                    {"range": [50, 70], "color": "#d1fae5"},
                    {"range": [70, 90], "color": "#bfdbfe"},
                    {"range": [90, 100], "color": "#c7d2fe"},
                ],
                "threshold": {"line": {"color": "#dc2626", "width": 4},
                              "thickness": 0.75, "value": 50},
            },
        ))
        fig.update_layout(height=320, margin=dict(t=40, b=10))
        st.plotly_chart(fig, use_container_width=True)
    with g2:
        st.subheader("💡 Interpretation")
        if pi >= 90:
            st.success("🟣 **Outstanding!** Top-tier potential.")
        elif pi >= 70:
            st.info("🔵 **Strong!** On track for Elite tier.")
        elif pi >= 50:
            st.warning("🟢 **Solid.** Consistent effort will push higher.")
        elif pi >= 30:
            st.warning("🟡 **Moderate.** Significant room for growth.")
        else:
            st.error("🟠 **Needs Focus.** See improvement levers below.")

    # Batch prediction
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    st.subheader("📋 Batch Prediction: All Students Tier Forecast")
    all_probs = pipe.predict_proba(X)[:, 1]
    all_pi = pd.Series((all_probs * 100).round(1), index=X.index)
    all_pred = all_pi.apply(predict_tier_from_potential)

    batch_rows = []
    for tier in TIER_ORDER:
        a = (df.loc[X.index, "Tier"] == tier).sum()
        p = (all_pred == tier).sum()
        d = p - a
        avg_pi = all_pi[all_pred == tier].mean() if (all_pred == tier).any() else 0
        batch_rows.append({"Tier": tier, "Actual": a, "Predicted": p,
                          "Change": f"+{d}" if d > 0 else str(d),
                          "Avg Potential Index": f"{avg_pi:.1f}"})
    st.dataframe(pd.DataFrame(batch_rows), use_container_width=True, hide_index=True)

    # Centre-wise
    if det["center"]:
        st.subheader("🏫 Centre-wise Predicted Tier Distribution")
        cpred_rows = []
        for centre in sorted(df[det["center"]].unique()):
            cm = df.loc[X.index, det["center"]] == centre
            cp = all_pred[cm]
            if len(cp) > 0:
                row = {"Centre": centre, "Total": len(cp)}
                for tier in TIER_ORDER:
                    row[tier.split(" ", 1)[1]] = (cp == tier).sum()
                cpred_rows.append(row)
        if cpred_rows:
            st.dataframe(pd.DataFrame(cpred_rows), use_container_width=True, hide_index=True)

    # Key levers
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    st.subheader("🔑 Key Levers for Improvement")
    raw_coefs = pipe.named_steps["lr"].coef_[0]
    impact = pd.Series(raw_coefs, index=feat_names).sort_values(ascending=False)
    for feat, coef in impact.head(3).items():
        current = sliders[feat]
        top = float(X[feat].quantile(0.9))
        gap = top - current
        if gap > 0.5:
            st.markdown(f"- **{feat}**: Current = `{current:.1f}` → Top 10% ≈ `{top:.1f}` "
                        f"(room: **+{gap:.1f}**)")
        else:
            st.markdown(f"- **{feat}**: `{current:.1f}` ✅ Already near top!")


# ██████████████████████████████████████████████
#  PAGE: SUMMARY REPORT
# ██████████████████████████████████████████████
elif page == "📄 Summary Report":
    st.markdown('<div class="main-header">📄 Summary Report</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Download a printable Word document with all trends & predictions</div>',
                unsafe_allow_html=True)
    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)

    st.markdown("""
    This report includes:
    - **Executive Summary** — Total students, centres, averages
    - **Tier Distribution** — Counts and percentages
    - **Centre-wise Performance** — Comparison table
    - **Test Score Trends** — Mean, median, std for every test + trend direction
    - **Predicted vs Actual Tiers** — Side-by-side comparison
    - **All Students Ranked** — Full table with Potential Index and predicted tier
    - **Key Insights & Recommendations** — Action items
    """)

    if st.button("📥 Generate & Download Word Report", type="primary", use_container_width=True):
        with st.spinner("Generating report..."):
            doc = generate_summary_report(df, det)
            buffer = io.BytesIO()
            doc.save(buffer)
            buffer.seek(0)
        st.success("✅ Report generated!")
        st.download_button(
            label="📄 Download Report (.docx)",
            data=buffer.getvalue(),
            file_name=f"Academic_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

    st.markdown('<hr class="section-divider">', unsafe_allow_html=True)
    st.subheader("📋 Report Preview")

    with st.expander("Preview: Executive Summary", expanded=True):
        mc1, mc2, mc3, mc4 = st.columns(4)
        mc1.metric("Total Students", len(df))
        mc2.metric("Centres", df[det["center"]].nunique() if det["center"] else "N/A")
        if det["avg_ncert"] and det["avg_ncert"] in df.columns:
            mc3.metric("Avg NCERT", f"{df[det['avg_ncert']].mean():.1f}")
        if det["final_exam"] and det["final_exam"] in df.columns:
            mc4.metric("Avg Final", f"{df[det['final_exam']].mean():.1f}")

    if "Tier" in df.columns:
        with st.expander("Preview: Tier Distribution"):
            freq = df["Tier"].value_counts().reindex(TIER_ORDER).fillna(0).astype(int)
            pct = (freq / freq.sum() * 100).round(1)
            st.dataframe(pd.DataFrame({"Count": freq, "%": pct}), use_container_width=True)
