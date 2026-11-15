"""Benchmark for NFR-05 / U-06 (DS-07 style scaling series).
Run on the reference laptop (local) AND against the deployed host's code path:
    python bench.py            -> prints a table and writes nothing to disk unless --csv is given
The deployed-host timings are taken from the in-app Performance log (step 8)."""
import argparse
import io
import platform
import time

import numpy as np
import pandas as pd

from swiftstat_core import methods as M
from swiftstat_core import quality as Q
from swiftstat_core import recommend as R
from swiftstat_core import types as T
from swiftstat_core.explain import apa_sentence, explanation, transparency_record
from swiftstat_core.io import load_dataset
from swiftstat_core.report import build_pdf


def make(n, k=50, seed=1):
    rng = np.random.default_rng(seed)
    cols = {}
    for j in range(k):
        m = j % 5
        if m == 0:
            cols[f"num{j}"] = rng.gamma(4, 2, n).round(2)
        elif m == 1:
            cols[f"lik{j}"] = rng.integers(1, 6, n)
        elif m == 2:
            cols[f"grp{j}"] = rng.choice(["Alpha", "Bravo", "Charlie"], n)
        elif m == 3:
            cols[f"bin{j}"] = rng.choice(["Yes", "No"], n)
        else:
            cols[f"x{j}"] = rng.normal(50, 10, n).round(3)
    df = pd.DataFrame(cols)
    buf = io.StringIO()
    df.to_csv(buf, index=False)
    return buf.getvalue().encode()


def run(n, reps=5):
    data = make(n)
    out = {"rows": n, "cols": 50, "MB": len(data) / 2**20}
    t = []
    for _ in range(reps):
        t0 = time.perf_counter()
        df, _ = load_dataset(data, "bench.csv")
        types = T.classify_all(df).set_index("column")["type"].to_dict()
        Q.detect(df, types)
        t.append(time.perf_counter() - t0)
    out["load+quality_s"] = float(np.median(t))
    td = T.build_typed(df, types)
    cases = {
        "correlation": lambda: (R.recommend("relationship", td, types, .05, x="num0", y="x4", independence=True), M.pearson(td["num0"], td["x4"])),
        "welch_t": lambda: (R.recommend("difference", td, types, .05, y="x4", group="bin3", independence=True), M.welch_t(td["x4"], td["bin3"]), M.bootstrap_mean_diff(td["x4"], td["bin3"])),
        "anova+kruskal": lambda: (R.recommend("difference", td, types, .05, y="x4", group="grp2", independence=True), M.welch_anova(td["x4"], td["grp2"]), M.kruskal(td["x4"], td["grp2"])),
        "chi_square": lambda: (R.recommend("association", td, types, .05, x="grp2", y="bin3", independence=True), M.chi_square(td["grp2"], td["bin3"])),
        "ols_10_predictors": lambda: (R.recommend("prediction", td, types, .05, y="x4", predictors=[f"x{j}" for j in range(9, 50, 5)] + ["num0"], independence=True),
                                      M.ols(td["x4"], td[[f"x{j}" for j in range(9, 50, 5)] + ["num0"]])),
    }
    worst = 0
    for name, fn in cases.items():
        ts = []
        for _ in range(reps):
            t0 = time.perf_counter()
            fn()
            ts.append(time.perf_counter() - t0)
        out[f"{name}_s"] = float(np.median(ts))
        worst = max(worst, out[f"{name}_s"])
    out["worst_analysis_s"] = worst
    res = M.welch_t(td["x4"], td["bin3"])
    item = {"title": "bench", "apa": apa_sentence(res), "explanation": explanation(res, .05, [], False),
            "checks": pd.DataFrame([{"Assumption": "-", "Applies to": "-", "Status": "-", "Evidence": "-"}]),
            "transparency": transparency_record(res, .05, [], [], [], False, None), "table": res.table,
            "chart_kind": "box", "chart_data": {"Yes": td.loc[td.bin3 == "Yes", "x4"].dropna().to_numpy(),
                                                "No": td.loc[td.bin3 == "No", "x4"].dropna().to_numpy()}}
    ts = []
    for _ in range(3):
        t0 = time.perf_counter()
        build_pdf({"File": "bench"}, T.classify_all(df), None, [], [item] * 5)
        ts.append(time.perf_counter() - t0)
    out["pdf_5_analyses_s"] = float(np.median(ts))
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", help="optional path to save results")
    a = ap.parse_args()
    print(f"Machine: {platform.platform()} | {platform.processor() or 'cpu'} | Python {platform.python_version()}")
    rows = [run(n) for n in (1000, 2500, 5000, 7500, 10000)]
    res = pd.DataFrame(rows)
    pd.set_option("display.width", 200)
    print(res.round(3).to_string(index=False))
    if a.csv:
        res.to_csv(a.csv, index=False)
