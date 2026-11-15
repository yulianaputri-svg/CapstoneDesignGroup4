"""SwiftStat — guided, transparent statistics for students (Capstone Design, Group 4).

Run locally:   pip install -r requirements.txt   then   streamlit run app.py
Concept A (server-hosted Streamlit). All data lives in st.session_state for the session only.
"""
from __future__ import annotations

import io
import time
from contextlib import contextmanager
from datetime import datetime, timedelta

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from scipy import stats

from swiftstat_core import assumptions as A
from swiftstat_core import config as C
from swiftstat_core import methods as M
from swiftstat_core import quality as Q
from swiftstat_core import recommend as R
from swiftstat_core import types as T
from swiftstat_core.explain import apa_sentence, explanation, transparency_record
from swiftstat_core.io import EnvelopeError, list_sheets, load_dataset
from swiftstat_core.report import build_pdf
from swiftstat_core.sample import SEEDED_ISSUES, sample_csv_bytes

st.set_page_config(page_title="SwiftStat", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

# ============================================================== style
st.markdown("""
<style>
:root { --ink:#14213D; --accent:#1F6FEB; --soft:#EEF3FB; --ok:#1A7F37; --warn:#9A6700; --bad:#CF222E; }
.block-container { padding-top: 1.6rem; max-width: 1250px; }
h1, h2, h3 { color: var(--ink); letter-spacing: -0.01em; }
.ss-hero { background: linear-gradient(120deg,#14213D 0%,#1F6FEB 100%); color: #fff; padding: 22px 26px;
           border-radius: 16px; margin-bottom: 14px; }
.ss-hero h1 { color:#fff; margin:0; font-size: 2.0rem; }
.ss-hero p { margin: 4px 0 0 0; opacity: .9; }
.ss-card { background: var(--soft); border: 1px solid #D5E1F5; border-radius: 12px; padding: 14px 16px; margin: 6px 0 10px 0; }
.ss-card.warn { background:#FFF8E6; border-color:#F2D58A; }
.ss-card.bad { background:#FFEFEF; border-color:#F5B5B5; }
.ss-card.ok { background:#EAF7EE; border-color:#B4E2C1; }
.ss-pill { display:inline-block; padding:2px 10px; border-radius:999px; font-size:.78rem; font-weight:600; margin-right:6px; }
.pill-met { background:#DDF4E4; color:#1A7F37; } .pill-not { background:#FFE2E0; color:#CF222E; }
.pill-na { background:#EEE; color:#555; } .pill-rev { background:#FFF1C9; color:#9A6700; }
.ss-step { font-size:.8rem; color:#57606A; text-transform:uppercase; letter-spacing:.06em; }
.ss-path li { margin-bottom: 4px; }
</style>
""", unsafe_allow_html=True)

STEPS = ["1 · Upload", "2 · Variables", "3 · Data quality", "4 · Explore", "5 · Analyse", "6 · Report",
         "📘 Test guide", "🔒 Privacy & performance"]

# ============================================================== session state


def init_state():
    ss = st.session_state
    defaults = dict(raw=None, info=None, types_df=None, types_confirmed=False, work=None, change_log=[],
                    resolved={}, analyses=[], perf=[], alpha=C.DEFAULT_ALPHA, independence=False,
                    last_active=datetime.now(), step=STEPS[0], file_bytes=None, file_name=None, last_result=None)
    for k, v in defaults.items():
        if k not in ss:
            ss[k] = v


def clear_session(reason: str = ""):
    keep = {"step"}
    for k in list(st.session_state.keys()):
        if k not in keep:
            del st.session_state[k]
    init_state()
    st.session_state.step = STEPS[0]
    if reason:
        st.session_state["_cleared_reason"] = reason


init_state()
# idle timeout (D-10)
if datetime.now() - st.session_state.last_active > timedelta(minutes=C.SESSION_IDLE_MINUTES) and st.session_state.raw is not None:
    clear_session(f"Your data was cleared after {C.SESSION_IDLE_MINUTES} minutes of inactivity (privacy rule NFR-04).")
st.session_state.last_active = datetime.now()


@contextmanager
def timed(label: str, budget_key: str | None = None):
    t0 = time.perf_counter()
    yield
    dt = time.perf_counter() - t0
    st.session_state.perf = st.session_state.perf[-49:]
    st.session_state.perf.append({"time": datetime.now().strftime("%H:%M:%S"), "step": label,
                                  "seconds": round(dt, 3), "target_s": C.PERF_TARGETS_S.get(budget_key, None),
                                  "rows": None if st.session_state.work is None else len(st.session_state.work)})


def types_map() -> dict:
    tdf = st.session_state.types_df
    return {} if tdf is None else dict(zip(tdf["column"], tdf["type"]))


def typed() -> pd.DataFrame:
    return T.build_typed(st.session_state.work, types_map())


def cols_of(*kinds):
    return [c for c, t in types_map().items() if t in kinds]


def pill(status: str) -> str:
    cls = {"met": "pill-met", "not met": "pill-not", "cannot be tested": "pill-na", "declared": "pill-met",
           "not declared": "pill-rev", "user review": "pill-rev", "warning": "pill-rev"}.get(status, "pill-na")
    return f"<span class='ss-pill {cls}'>{status}</span>"


def card(html: str, kind: str = ""):
    st.markdown(f"<div class='ss-card {kind}'>{html}</div>", unsafe_allow_html=True)


def step_done(i: int) -> bool:
    ss = st.session_state
    return [ss.raw is not None, ss.types_confirmed, ss.types_confirmed and bool(ss.change_log) or False,
            ss.types_confirmed, bool(ss.analyses), False, False, False][i]


# ============================================================== sidebar
with st.sidebar:
    st.markdown("## 📊 SwiftStat")
    st.caption("From raw dataset to an explained, reportable result — with every step visible.")
    labels = [("✅ " if step_done(i) else "") + s for i, s in enumerate(STEPS)]
    idx = STEPS.index(st.session_state.step)
    choice = st.radio("Workflow", labels, index=idx, label_visibility="collapsed")
    st.session_state.step = STEPS[labels.index(choice)]
    st.divider()
    st.session_state.alpha = st.select_slider("Significance level α", options=list(C.ALPHA_CHOICES),
                                              value=st.session_state.alpha,
                                              help="Default 0.05 (course convention, D-03). Shown in every result.")
    if st.session_state.raw is not None:
        n, k = st.session_state.work.shape
        st.metric("Rows × columns (working copy)", f"{n:,} × {k}")
        st.caption(f"🔒 Session-only data · auto-clear after {C.SESSION_IDLE_MINUTES} min idle")
        if st.button("🗑️ Clear my data now", use_container_width=True):
            clear_session("Your data and results were removed from this session.")
            st.rerun()
    st.divider()
    st.caption(f"{C.APP_NAME} {C.APP_VERSION} · Capstone Design Group 4 · President University")

ss = st.session_state

if ss.get("_cleared_reason"):
    st.info(ss.pop("_cleared_reason"))

# ============================================================== 1 upload
if ss.step == STEPS[0]:
    st.markdown("""<div class='ss-hero'><h1>SwiftStat</h1>
    <p>Upload a dataset → confirm variable types → fix data-quality issues with your approval →
    get a recommended test with assumptions checked → read a plain-language explanation → download a report.</p></div>""",
                unsafe_allow_html=True)
    card("🔒 <b>Privacy notice.</b> Your file is processed on the application server <b>only for this session</b>. "
         "It is never written to disk, never sent to any other service, and is removed when you close the tab, "
         f"press <i>Clear my data</i>, or after {C.SESSION_IDLE_MINUTES} minutes of inactivity. "
         "<b>Do not upload names, phone numbers, student IDs or other personal data</b> unless you are authorised to "
         "(UU PDP No. 27/2022).")
    c1, c2 = st.columns([3, 2])
    with c1:
        up = st.file_uploader("Upload a .csv or .xlsx file (max 5 MB, 10–10,000 rows, 2–50 columns)",
                              type=["csv", "xlsx"])
        if up is not None and up.name != ss.get("last_upload"):
            ss.file_bytes, ss.file_name, ss.last_upload = up.getvalue(), up.name, up.name
            ss.raw = None
    with c2:
        st.markdown("**No data at hand?**")
        if st.button("▶ Try the demo dataset (120 students, 6 seeded issues)", use_container_width=True):
            ss.file_bytes, ss.file_name = sample_csv_bytes(), "swiftstat_demo_students.csv"
        with st.expander("What does SwiftStat accept?"):
            st.markdown(f"""
- **.csv** (comma or semicolon, UTF-8, decimal point or comma) and **.xlsx** (one sheet, first table)
- One header row within rows 1–10, no merged header cells
- {C.MIN_ROWS}–{C.MAX_ROWS:,} rows, {C.MIN_COLS}–{C.MAX_COLS} columns, ≤ {C.MAX_FILE_MB} MB
- One observation per row ("tidy" layout)""")

    if ss.file_bytes is not None:
        opts = {}
        oc1, oc2, oc3 = st.columns(3)
        try:
            if ss.file_name.lower().endswith(".xlsx"):
                sheets = list_sheets(ss.file_bytes)
                opts["sheet"] = oc1.selectbox("Sheet", sheets)
            else:
                d = oc1.selectbox("Delimiter", ["Auto-detect", "Comma ,", "Semicolon ;"])
                opts["delimiter"] = None if d.startswith("Auto") else d[-1]
            hdr = oc2.selectbox("Header row", ["Auto-detect"] + [str(i) for i in range(1, C.HEADER_SEARCH_ROWS + 1)])
            opts["header_row"] = None if hdr.startswith("Auto") else int(hdr) - 1
            oc3.write("")
            oc3.write("")
            auto_demo = ss.raw is None and ss.file_name.startswith("swiftstat_demo")
            if oc3.button("Load file", type="primary", use_container_width=True) or auto_demo:
                with timed("Load file + type suggestion", "load_and_quality"):
                    df, info = load_dataset(ss.file_bytes, ss.file_name, **opts)
                    ss.raw, ss.info, ss.work = df, info, df.copy()
                    ss.types_df = T.classify_all(df)
                    ss.types_confirmed, ss.change_log, ss.resolved, ss.analyses = False, [], {}, []
                st.toast("File loaded ✔")
        except EnvelopeError as e:
            card(f"⛔ <b>{e.reason}</b><br>Next step: {e.next_step}", "bad")

    if ss.raw is not None:
        info = ss.info
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Rows", f"{info.n_rows:,}")
        m2.metric("Columns", info.n_cols)
        m3.metric("File", info.file_type.upper(), f"{info.size_kb:.0f} KB", delta_color="off")
        m4.metric("Header row", info.header_row)
        if info.renamed_columns:
            st.warning("Renamed columns: " + "; ".join(f"'{a}' → '{b}'" for a, b in info.renamed_columns))
        if ss.file_name.startswith("swiftstat_demo"):
            with st.expander("Seeded issues in the demo file (so you can check that SwiftStat finds them)"):
                st.markdown("\n".join(f"- {s}" for s in SEEDED_ISSUES))
        st.dataframe(ss.raw.head(30), use_container_width=True, height=330)
        st.success("Next: go to **2 · Variables** to confirm the type of each column.")
        if st.button("Continue → 2 · Variables", type="primary"):
            ss.step = STEPS[1]
            st.rerun()

# ============================================================== 2 variables
elif ss.step == STEPS[1]:
    st.markdown("<div class='ss-step'>Step 2 of 6</div>", unsafe_allow_html=True)
    st.header("Confirm variable types")
    if ss.raw is None:
        st.info("Upload a file first.")
        st.stop()
    st.caption("SwiftStat suggests a type for every column using explicit rules (Table 4.9). "
               "Correct anything that is wrong — **no analysis runs until you confirm**.")
    edited = st.data_editor(
        ss.types_df, hide_index=True, use_container_width=True, height=min(60 + 36 * len(ss.types_df), 620),
        column_config={
            "column": st.column_config.TextColumn("Column", disabled=True),
            "suggested": st.column_config.TextColumn("Suggested", disabled=True),
            "type": st.column_config.SelectboxColumn("Your choice", options=T.TYPES, required=True),
            "reason": st.column_config.TextColumn("Why (rule applied)", disabled=True, width="large"),
            "missing": st.column_config.NumberColumn("Missing", disabled=True),
            "examples": st.column_config.TextColumn("Examples", disabled=True),
        }, key="types_editor")
    changed = (edited["type"] != edited["suggested"]).sum()
    c1, c2 = st.columns([1, 3])
    if c1.button("✔ Confirm types", type="primary", use_container_width=True):
        ss.types_df = edited
        ss.types_confirmed = True
        for _, r in edited[edited["type"] != edited["suggested"]].iterrows():
            ss.change_log.append({"time": datetime.now().strftime("%H:%M:%S"), "issue": "Type reclassified",
                                  "column": r["column"], "action": f"{r['suggested']} → {r['type']}",
                                  "rows_affected": 0, "before": r["suggested"], "after": r["type"],
                                  "data_changed": "No (interpretation)"})
        st.toast("Types confirmed ✔")
        ss.step = STEPS[2]
        st.rerun()
    c2.caption(f"{changed} type(s) changed from the suggestion. Reclassifications are recorded in the "
               "transparency record (e.g. treating a Likert item as numeric).")
    with st.expander("Classification rules"):
        st.markdown(f"""
| Type | Rule (non-missing values) | Used for |
|---|---|---|
| Numeric | ≥ 95% parse as numbers, not ordinal by the next rule | mean-based methods |
| Ordinal | whole numbers with {C.ORDINAL_MIN_LEVELS}–{C.ORDINAL_MAX_LEVELS} distinct values (Likert) | rank-based methods |
| Categorical | text or codes with 2–{C.CATEGORICAL_MAX_LEVELS} distinct values | groups, association |
| Date | ≥ 95% parse as dates | descriptives only |
| Identifier / free text | > {C.CATEGORICAL_MAX_LEVELS} distinct text values or all unique | excluded |""")

# ============================================================== 3 quality
elif ss.step == STEPS[2]:
    st.markdown("<div class='ss-step'>Step 3 of 6</div>", unsafe_allow_html=True)
    st.header("Data quality check")
    if not ss.types_confirmed:
        st.info("Confirm variable types first (step 2).")
        st.stop()
    # memoised in the user's own session (NOT st.cache_data, which is shared across users -> privacy)
    sig = (len(ss.change_log), len(ss.resolved), ss.work.shape)
    if ss.get("_issues_sig") != sig:
        with timed("Quality check", "load_and_quality"):
            ss._issues = Q.detect(ss.work, types_map())
        ss._issues_sig = sig
    issues = ss._issues
    open_issues = [i for i in issues if i.key not in ss.resolved]
    score = Q.quality_score(ss.work, open_issues)
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Data health score", f"{score:.1f}%", help="Share of cells not involved in an open issue (outliers not counted).")
    m2.metric("Issues found", len(issues))
    m3.metric("Still open", len(open_issues))
    m4.metric("Changes applied", sum(1 for e in ss.change_log if e.get("data_changed") == "Yes"))
    st.progress(min(score / 100, 1.0))
    if any(i.kind == "typo" for i in open_issues):
        st.caption("Possible typos are never merged in bulk — review each suggestion individually.")
    st.caption("Nothing changes until you confirm an option. One decision per issue type per column, with a preview "
               "of the affected rows (D-05). Every decision is logged.")
    bulk = [i for i in open_issues if i.kind != "typo"]
    if bulk and st.button("Apply the safe default to all open issues"):
        for it in bulk:
            opt = Q.OPTIONS[it.kind][0][0]
            ss.work, entry = Q.apply_option(ss.work, it, opt)
            ss.change_log.append(entry)
            ss.resolved[it.key] = opt
        st.rerun()
    if not issues:
        card("✅ No rule-defined issues were found. You can go straight to <b>Explore</b> or <b>Analyse</b>.", "ok")
    for it in issues:
        done = it.key in ss.resolved
        icon = "✅" if done else {"outlier": "📍", "missing": "⬜", "duplicate": "📑"}.get(it.kind, "⚠️")
        with st.expander(f"{icon} {Q.ISSUE_TITLES[it.kind]} — {it.column} ({it.count})", expanded=not done and it.kind != "outlier"):
            st.write(it.detail)
            st.dataframe(Q.preview_rows(ss.work, it), use_container_width=True)
            if done:
                st.success(f"Decision recorded: {dict(Q.OPTIONS[it.kind]).get(ss.resolved[it.key])}")
            else:
                opts = Q.OPTIONS[it.kind]
                pick = st.radio("How should SwiftStat handle this?", [o[1] for o in opts], key=f"opt_{it.key}")
                if st.button("Confirm", key=f"btn_{it.key}", type="primary"):
                    code = [o[0] for o in opts if o[1] == pick][0]
                    ss.work, entry = Q.apply_option(ss.work, it, code)
                    ss.change_log.append(entry)
                    ss.resolved[it.key] = code
                    st.rerun()
    st.subheader("Change log")
    if ss.change_log:
        log = pd.DataFrame(ss.change_log)
        st.dataframe(log, use_container_width=True, hide_index=True)
        c1, c2 = st.columns(2)
        c1.download_button("⬇ Change log (CSV)", log.to_csv(index=False).encode(), "swiftstat_change_log.csv")
        c2.download_button("⬇ Cleaned dataset (CSV)", ss.work.to_csv(index=False).encode(), "swiftstat_cleaned.csv")
    else:
        st.caption("No decisions yet.")

# ============================================================== 4 explore
elif ss.step == STEPS[3]:
    st.markdown("<div class='ss-step'>Step 4 of 6</div>", unsafe_allow_html=True)
    st.header("Explore your variables")
    if not ss.types_confirmed:
        st.info("Confirm variable types first (step 2).")
        st.stop()
    td = typed()
    tm = types_map()
    usable = [c for c, t in tm.items() if t != "identifier"]
    tab1, tab2, tab3 = st.tabs(["One variable", "Overview of all variables", "Relationships map"])
    with tab1:
        col = st.selectbox("Variable", usable)
        t = tm[col]
        s = td[col]
        left, right = st.columns([1, 2])
        if t == "numeric":
            d = M.describe_numeric(s)
            left.dataframe(pd.Series(d, name=col).map(lambda v: f"{v:.3f}" if isinstance(v, float) else v),
                           use_container_width=True)
            v = s.dropna()
            ch = right.radio("Chart", ["Histogram", "Box plot", "Q-Q plot"], horizontal=True)
            if ch == "Histogram":
                fig = px.histogram(v, nbins=30, color_discrete_sequence=["#1F6FEB"])
            elif ch == "Box plot":
                fig = px.box(v, points="outliers", color_discrete_sequence=["#1F6FEB"])
            else:
                (osm, osr), (sl, ic, _) = stats.probplot(v, dist="norm")
                fig = go.Figure([go.Scatter(x=osm, y=osr, mode="markers", name="data", marker=dict(color="#1F6FEB")),
                                 go.Scatter(x=osm, y=sl * np.array(osm) + ic, mode="lines", name="normal line",
                                            line=dict(color="#14213D"))])
                fig.update_layout(xaxis_title="Theoretical quantiles", yaxis_title="Sample quantiles")
            fig.update_layout(showlegend=False, height=380, margin=dict(t=20, l=10, r=10, b=10))
            right.plotly_chart(fig, use_container_width=True)
            c = A.normality(v, col, ss.alpha)
            right.markdown(f"Normality: {pill(c.status)} {c.detail}", unsafe_allow_html=True)
        elif t in ("ordinal", "categorical"):
            d = M.describe_ordinal(s) if t == "ordinal" else M.describe_categorical(s)
            left.dataframe(pd.Series(d, name=col).astype(str), use_container_width=True)
            ft = M.frequency_table(s)
            left.dataframe(ft, use_container_width=True)
            fig = px.bar(ft.reset_index(), x=ft.index.name or "index", y="Frequency", text="Percent",
                         color_discrete_sequence=["#1F6FEB"])
            fig.update_layout(height=380, margin=dict(t=20, l=10, r=10, b=10), xaxis_title=col)
            right.plotly_chart(fig, use_container_width=True)
        elif t == "date":
            left.write({"Valid n": int(s.notna().sum()), "Missing n": int(s.isna().sum()),
                        "First": str(s.min()), "Last": str(s.max())})
    with tab2:
        rows = []
        for c, t in tm.items():
            if t == "identifier":
                continue
            s = td[c]
            r = {"Variable": c, "Type": t, "Valid n": int(s.notna().sum()), "Missing": int(s.isna().sum())}
            if t == "numeric":
                r.update({"Mean": s.mean(), "SD": s.std(), "Median": s.median()})
            elif t == "ordinal" and pd.api.types.is_numeric_dtype(s):
                r.update({"Median": s.median()})
            else:
                r.update({"Mode": s.mode().iloc[0] if s.notna().any() else ""})
            rows.append(r)
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    with tab3:
        nums = [c for c in cols_of("numeric", "ordinal") if pd.api.types.is_numeric_dtype(td[c])]
        if len(nums) >= 2:
            cm = td[nums].corr(method="spearman")
            fig = px.imshow(cm, text_auto=".2f", color_continuous_scale="RdBu", zmin=-1, zmax=1, aspect="auto")
            fig.update_layout(height=520, margin=dict(t=20, l=10, r=10, b=10))
            st.plotly_chart(fig, use_container_width=True)
            st.caption("Spearman ρ between numeric/ordinal variables — an exploration aid, not a test. "
                       "Use step 5 to test a specific relationship with assumptions checked.")
        else:
            st.info("At least two numeric or ordinal variables are needed.")

# ============================================================== 5 analyse
elif ss.step == STEPS[4]:
    st.markdown("<div class='ss-step'>Step 5 of 6</div>", unsafe_allow_html=True)
    st.header("Method advisor & analysis")
    if not ss.types_confirmed:
        st.info("Confirm variable types first (step 2).")
        st.stop()
    td = typed()
    tm = types_map()
    open_n = len([i for i in Q.detect(ss.work, tm) if i.key not in ss.resolved and i.kind != "outlier"])
    if open_n:
        card(f"⚠️ {open_n} data-quality issue(s) are still open. Results are computed on the current working copy; "
             "consider resolving them in step 3 first.", "warn")
    q = st.radio("1️⃣ What is your research question?", list(R.QUESTIONS.keys()),
                 format_func=lambda k: R.QUESTIONS[k], horizontal=False)
    num_like = cols_of("numeric", "ordinal")
    cats = cols_of("categorical")
    kw = {}
    c1, c2, c3 = st.columns(3)
    if q == "relationship":
        kw["x"] = c1.selectbox("Variable X", num_like)
        kw["y"] = c2.selectbox("Variable Y", [c for c in num_like if c != kw["x"]])
    elif q == "difference":
        kw["y"] = c1.selectbox("Outcome (numeric / ordinal)", num_like)
        kw["group"] = c2.selectbox("Grouping variable", cats + [c for c in cols_of("ordinal")
                                                               if td[c].nunique() <= C.MAX_GROUPS and c != kw["y"]])
        if tm.get(kw["y"]) == "numeric":
            kw["target"] = c3.radio("2️⃣ What do you want to compare?", list(R.TARGETS.keys()),
                                    format_func=lambda k: R.TARGETS[k],
                                    help="This decides the hypothesis. Switching from means to ranks changes the "
                                         "question being answered — SwiftStat asks first instead of switching silently.")
    elif q == "association":
        kw["x"] = c1.selectbox("Variable A", cats)
        kw["y"] = c2.selectbox("Variable B", [c for c in cats if c != kw["x"]])
    elif q == "prediction":
        nums = cols_of("numeric")
        kw["y"] = c1.selectbox("Outcome (numeric)", nums)
        kw["predictors"] = c2.multiselect("Predictors (1–10 numeric)", [c for c in nums + cols_of("ordinal") if c != kw["y"]])
    elif q == "paired":
        kw["x"] = c1.selectbox("Measurement 1 (e.g. before)", num_like)
        kw["y"] = c2.selectbox("Measurement 2 (e.g. after)", [c for c in num_like if c != kw["x"]])
        kw["target"] = c3.radio("Compare", list(R.TARGETS.keys()), format_func=lambda k: R.TARGETS[k])
    ss.independence = st.checkbox("I declare that each row is a different, independent case (e.g. one respondent per row). "
                                  "This cannot be tested from the file.", value=ss.independence)
    if any(v in (None, []) for v in kw.values()):
        st.info("Choose the variables above.")
        st.stop()

    with timed("Assumption checks + recommendation", "analysis"):
        rec = R.recommend(q, td, tm, ss.alpha, independence=ss.independence, **kw)

    st.subheader("3️⃣ Recommendation")
    if rec.blocked:
        card(f"⛔ <b>This analysis cannot run.</b> {rec.blocked}<br>Next step: choose other variables, resolve "
             "missing values, or merge sparse groups in step 3.", "bad")
        st.stop()
    lc, rc = st.columns([3, 2])
    with lc:
        card(f"<span class='ss-step'>Recommended</span><h3 style='margin:2px 0'>{M.METHOD_NAMES[rec.method]}</h3>"
             + ("<span class='ss-pill pill-rev'>kept on robustness grounds</span>" if rec.robustness_used else ""), "ok")
        st.markdown("**Why — decision path**")
        st.markdown("<ol class='ss-path'>" + "".join(f"<li>{p}</li>" for p in rec.path) + "</ol>", unsafe_allow_html=True)
    with rc:
        st.markdown("**Assumption checks**")
        for c in rec.checks:
            st.markdown(f"{pill(c.status)} **{c.name}** · {c.applies_to}<br><small>{c.detail}</small>",
                        unsafe_allow_html=True)
    if rec.question_change:
        p_, a_ = rec.question_change
        prim_q, alt_q, changes = R.QUESTION_CHANGE[rec.question_change]
        kind = "warn" if changes.startswith(("Yes", "Partly")) else ""
        card(f"🔁 <b>Does switching from {M.METHOD_NAMES[p_]} to {M.METHOD_NAMES[a_]} change your question?</b><br>"
             f"<b>{M.METHOD_NAMES[p_]}</b> answers: {prim_q}<br><b>{M.METHOD_NAMES[a_]}</b> answers: {alt_q}<br>"
             f"<b>{changes}</b>", kind)
    for w in rec.warnings:
        st.warning(w)

    st.subheader("4️⃣ Run")
    options = list(dict.fromkeys([rec.method] + rec.alternatives))
    chosen = st.selectbox("Method", options, format_func=lambda m: M.METHOD_NAMES[m] + (" (recommended)" if m == rec.method else ""))
    overridden = chosen != rec.method
    if overridden:
        st.warning(f"You chose {M.METHOD_NAMES[chosen]} instead of the recommended {M.METHOD_NAMES[rec.method]}. "
                   "This override will be recorded in the transparency record.")
        key = (rec.method, chosen) if (rec.method, chosen) in R.QUESTION_CHANGE else (chosen, rec.method)
        if key in R.QUESTION_CHANGE:
            st.caption("Question check: " + R.QUESTION_CHANGE[key][2])

    if st.button("▶ Run analysis", type="primary"):
        a = ss.alpha
        with timed(f"Analysis: {M.METHOD_NAMES[chosen]}", "analysis"):
            if q == "relationship" or q == "paired":
                res = M.METHODS[chosen](td[kw["x"]], td[kw["y"]], a)
                chart = ("scatter", {"x": td[kw["x"]], "y": td[kw["y"]], "xl": kw["x"], "yl": kw["y"]})
            elif q == "difference":
                res = M.METHODS[chosen](td[kw["y"]], td[kw["group"]], a)
                dd = pd.DataFrame({"y": td[kw["y"]], "g": td[kw["group"]]}).dropna()
                chart = ("box", {str(l): dd.loc[dd["g"] == l, "y"].to_numpy() for l in dd["g"].unique()})
            elif q == "association":
                res = M.METHODS[chosen](td[kw["x"]], td[kw["y"]], a)
                chart = ("bar", res.table)
            else:
                res = M.ols(td[kw["y"]], td[kw["predictors"]].apply(pd.to_numeric, errors="coerce"), a)
                chart = ("resid", {"fitted": res.extra["fitted"], "resid": res.extra["resid"]})
            sens = []
            for sm in rec.sensitivity:
                if sm == chosen:
                    continue
                if q == "difference":
                    sens.append(M.METHODS[sm](td[kw["y"]], td[kw["group"]], a))
                else:
                    sens.append(M.METHODS[sm](td[kw["x"]], td[kw["y"]], a))
        ss.last_result = dict(res=res, chart=chart, sens=sens, rec=rec, chosen=chosen, overridden=overridden, q=q, kw=kw)

    lr = ss.get("last_result")
    if lr and lr["q"] == q:
        res, chart, sens = lr["res"], lr["chart"], lr["sens"]
        st.divider()
        st.subheader(f"Result — {res.method}")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric(res.statistic_name, f"{res.statistic:.3f}", f"df {res.df}" if res.df else None, delta_color="off")
        m2.metric("p-value", A.fmt_p(res.p), "significant" if res.p < ss.alpha else "not significant",
                  delta_color="normal" if res.p < ss.alpha else "off")
        m3.metric(res.effect_name or "Effect", f"{res.effect:.3f}", res.effect_label, delta_color="off")
        m4.metric("n used", res.n_used, f"{res.n_excluded} excluded" if res.n_excluded else None, delta_color="off")
        g1, g2 = st.columns([3, 2])
        kind, data = chart
        if kind == "scatter":
            dd = pd.DataFrame({data["xl"]: data["x"], data["yl"]: data["y"]}).dropna()
            fig = px.scatter(dd, x=data["xl"], y=data["yl"], trendline=None, color_discrete_sequence=["#1F6FEB"])
        elif kind == "box":
            long = pd.concat([pd.DataFrame({"group": k, "value": v}) for k, v in data.items()])
            fig = px.box(long, x="group", y="value", points="all", color="group")
        elif kind == "bar":
            pct = (data.div(data.sum(axis=1), axis=0) * 100).reset_index().melt(id_vars=data.index.name or "a")
            fig = px.bar(pct, x=pct.columns[0], y="value", color=pct.columns[1], barmode="stack",
                         labels={"value": "Row %"})
        else:
            fig = px.scatter(x=data["fitted"], y=data["resid"], labels={"x": "Fitted", "y": "Residual"},
                             color_discrete_sequence=["#1F6FEB"])
            fig.add_hline(y=0, line_color="#14213D")
        fig.update_layout(height=380, margin=dict(t=20, l=10, r=10, b=10), showlegend=kind == "bar")
        g1.plotly_chart(fig, use_container_width=True)
        if res.table is not None:
            g2.dataframe(res.table.round(4) if hasattr(res.table, "round") else res.table, use_container_width=True)
        if res.ci:
            g2.caption(f"{res.ci_label}: [{res.ci[0]:.3f}, {res.ci[1]:.3f}]")

        ex = explanation(res, ss.alpha, lr["rec"].warnings, lr["rec"].robustness_used)
        st.markdown("#### Plain-language explanation")
        for k in ("what", "n", "result", "direction", "caveat"):
            st.markdown(ex[k])
        st.markdown("**APA-style sentence (copy into your assignment)**")
        st.code(apa_sentence(res), language=None)
        sens_txt = ""
        if sens:
            st.markdown("#### Sensitivity check")
            for s in sens:
                agree = (s.p < ss.alpha) == (res.p < ss.alpha)
                sens_txt += f"{s.method}: {s.statistic_name} = {s.statistic:.3f}, p = {A.fmt_p(s.p)}. "
                card(f"{'✅' if agree else '⚠️'} <b>{s.method}</b> — {s.statistic_name} = {s.statistic:.3f}, "
                     f"p = {A.fmt_p(s.p)}"
                     + (f", CI [{s.ci[0]:.3f}, {s.ci[1]:.3f}]" if s.ci else "")
                     + f".<br>{'Same conclusion at α = ' + str(ss.alpha) if agree else 'Conclusion differs — report both and explain the assumption problem.'}"
                     + f"<br><small>Question: {s.question}</small>", "ok" if agree else "warn")
            sens_txt += "Conclusions agree." if all((s.p < ss.alpha) == (res.p < ss.alpha) for s in sens) else "Conclusions differ."
        if res.method in ("One-way ANOVA", "Welch ANOVA") and res.p < ss.alpha:
            with st.expander("Post-hoc: which groups differ? (Tukey HSD — Tier 2 preview)"):
                st.dataframe(M.tukey_hsd(td[lr["kw"]["y"]], td[lr["kw"]["group"]]).round(4), use_container_width=True)
        tr = transparency_record(res, ss.alpha, lr["rec"].checks, ss.change_log, lr["rec"].path,
                                 lr["overridden"], M.METHOD_NAMES[lr["rec"].method])
        with st.expander("🔍 Transparency record — how this result was produced"):
            st.dataframe(tr, hide_index=True, use_container_width=True)
        if st.button("➕ Add this analysis to the report"):
            qc = None
            if lr["rec"].question_change:
                pq, aq, ch = R.QUESTION_CHANGE[lr["rec"].question_change]
                qc = f"Primary method answers: {pq}. Method used answers: {aq}. {ch}"
            ss.analyses.append({
                "title": f"{res.method} — " + ", ".join(str(v) for v in lr["kw"].values() if isinstance(v, str)),
                "apa": apa_sentence(res), "explanation": ex,
                "checks": pd.DataFrame([c.as_row() for c in lr["rec"].checks]),
                "transparency": tr, "table": res.table if isinstance(res.table, pd.DataFrame) else None,
                "chart_kind": kind, "chart_data": data, "sensitivity": sens_txt or None, "question_change": qc})
            st.toast("Added to report ✔")

# ============================================================== 6 report
elif ss.step == STEPS[5]:
    st.markdown("<div class='ss-step'>Step 6 of 6</div>", unsafe_allow_html=True)
    st.header("Report")
    if ss.raw is None:
        st.info("Upload a file first.")
        st.stop()
    if not ss.analyses:
        st.info("No analyses added yet. Run an analysis in step 5 and press **Add this analysis to the report**.")
    for i, a in enumerate(ss.analyses):
        c1, c2 = st.columns([6, 1])
        c1.markdown(f"**{i + 1}. {a['title']}**  \n{a['apa']}")
        if c2.button("Remove", key=f"rm{i}"):
            ss.analyses.pop(i)
            st.rerun()
    st.divider()
    if st.button("📄 Build PDF report", type="primary", disabled=not ss.types_confirmed):
        info = ss.info
        meta = {"File": info.file_name, "Rows × columns (original)": f"{info.n_rows} × {info.n_cols}",
                "Rows × columns (after cleaning)": f"{ss.work.shape[0]} × {ss.work.shape[1]}",
                "Significance level α": f"{ss.alpha:g}",
                "Independence declared": "Yes" if ss.independence else "No",
                "Analyses included": str(len(ss.analyses))}
        issues = Q.detect(ss.raw, types_map())
        idf = pd.DataFrame([{"Issue": Q.ISSUE_TITLES[i.kind], "Column": i.column, "Count": i.count,
                             "Decision": dict(Q.OPTIONS[i.kind]).get(ss.resolved.get(i.key), "open")} for i in issues])
        with timed("PDF report", "report"):
            pdf = build_pdf(meta, ss.types_df, idf, ss.change_log, ss.analyses)
        st.download_button("⬇ Download PDF report", pdf, f"SwiftStat_report_{datetime.now():%Y%m%d_%H%M}.pdf",
                           mime="application/pdf")
    c1, c2 = st.columns(2)
    if ss.change_log:
        c1.download_button("⬇ Change log (CSV)", pd.DataFrame(ss.change_log).to_csv(index=False).encode(),
                           "swiftstat_change_log.csv")
    c2.download_button("⬇ Cleaned dataset (CSV)", ss.work.to_csv(index=False).encode(), "swiftstat_cleaned.csv")

# ============================================================== guide
elif ss.step == STEPS[6]:
    st.header("📘 Test guide — which test answers which question?")
    st.caption("Changing a test can change the question being answered. This table is the rule SwiftStat applies.")
    rows = []
    for (p_, a_), (pq, aq, ch) in R.QUESTION_CHANGE.items():
        rows.append({"Primary": M.METHOD_NAMES[p_], "Primary answers": pq, "Alternative": M.METHOD_NAMES[a_],
                     "Alternative answers": aq, "Does the question change?": ch})
    st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True, height=420)
    st.subheader("Method set (Tier 1)")
    st.markdown("""
| Question | Variables | Primary | Alternative when assumptions fail | Effect size |
|---|---|---|---|---|
| Relationship | 2 numeric | Pearson r | Spearman ρ / Kendall τ-b (n < 30 or many ties) | r, ρ, τ-b |
| Relationship | ordinal involved | Spearman ρ | Kendall τ-b | ρ, τ-b |
| Difference, 2 groups | numeric outcome | Welch t | Mann–Whitney U *(ranks)* or bootstrap CI *(still means)* | d, rank-biserial r |
| Difference, 3–10 groups | numeric outcome | ANOVA / Welch ANOVA | Kruskal–Wallis H *(ranks)* | η², ε² |
| Association | 2 categorical | χ² (no correction) | Fisher exact (2×2, expected < 5) | Cramér's V |
| Prediction | numeric outcome, 1–10 predictors | OLS | none (warnings) | R², adj. R² |
""")
    st.subheader("Normality rule (revised)")
    st.markdown(f"""
- Normality is **never** treated as met because a group has 30 or more cases.
- Status is **met** / **not met** (Shapiro–Wilk, α) or **cannot be tested** (n < 3 or > 5,000).
- A mean-based test may still be **kept on robustness grounds** only if every group with a failed check has
  n ≥ {C.ROBUST_MIN_N_PER_GROUP}, |skewness| ≤ {C.ROBUST_MAX_ABS_SKEW:g}, |excess kurtosis| ≤ {C.ROBUST_MAX_ABS_EXCESS_KURT:g}
  and ≤ {C.ROBUST_MAX_OUTLIER_SHARE:.0%} outliers. The status stays *not met* and a sensitivity check is shown.
- Thresholds status: **{C.NORMALITY_THRESHOLD_STATUS}**.
""")

# ============================================================== privacy & performance
elif ss.step == STEPS[7]:
    st.header("🔒 Privacy self-check & ⏱ performance log")
    st.caption("These panels exist so that NFR-04 (privacy) and NFR-05 (performance) can be demonstrated, not just claimed.")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("What this session holds")
        held = []
        for k in ["raw", "work", "types_df", "change_log", "analyses", "perf"]:
            v = ss.get(k)
            if isinstance(v, pd.DataFrame):
                held.append({"Item": k, "Kind": "table", "Size": f"{v.shape[0]}×{v.shape[1]}",
                             "Memory": f"{v.memory_usage(deep=True).sum() / 1024:.0f} KB"})
            elif isinstance(v, list):
                held.append({"Item": k, "Kind": "list", "Size": str(len(v)), "Memory": "—"})
        st.dataframe(pd.DataFrame(held), hide_index=True, use_container_width=True)
        st.markdown("""
**Design controls (verified by code review — see `PRIVACY_CHECKS.md`)**
- File is read from memory (`BytesIO`); no `open()`/`to_csv(path)` writes of dataset content
- PDF and charts are built in memory
- No analytics, no external API calls; Streamlit usage statistics disabled in `.streamlit/config.toml`
- Session cleared on *Clear my data*, tab close, or 30 min idle
""")
        if ss.raw is not None and st.button("🗑️ Clear my data now ", type="primary"):
            clear_session("Your data and results were removed from this session.")
            st.rerun()
    with c2:
        st.subheader("Performance log (this session)")
        if ss.perf:
            p = pd.DataFrame(ss.perf)
            p["within target"] = np.where(p["target_s"].isna(), "—", np.where(p["seconds"] <= p["target_s"], "✅", "❌"))
            st.dataframe(p, hide_index=True, use_container_width=True)
            st.download_button("⬇ Timing log (CSV) for benchmark U-06", p.to_csv(index=False).encode(), "swiftstat_timing.csv")
        else:
            st.caption("Timings appear after you load a file or run an analysis.")
        st.caption(f"Targets (s): {C.PERF_TARGETS_S} — status: {C.PERF_TARGET_STATUS}.")
