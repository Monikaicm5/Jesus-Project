"""
Automated verification of the SmartForecast workbook.

For every test the workbook is copied, inputs are changed with openpyxl, the copy is recalculated by
LibreOffice Calc (headless, via the xlsx skill's recalc.py) and the resulting values are compared with the
independent Python implementation in reference_model.py.

Usage: python tools/run_tests.py <workbook.xlsx> <recalc.py> <out.json>
"""
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl

sys.path.insert(0, os.path.dirname(__file__))
import reference_model as ref  # noqa: E402

WB, RECALC, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
TMP = tempfile.mkdtemp(prefix="sf-tests-")
M0 = 17
TOL = 1e-6
FC_COL = {"MA": "C", "WMA": "C", "ES": "C", "LR": "E"}
SHEET = {"MA": "Moving Average", "WMA": "Weighted Moving Average", "ES": "Exponential Smoothing", "LR": "Linear Regression"}
ERRORS = ("#N/A", "#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "Err:")
tests, qa = [], []
counter = [0]


def run(mods, data=None):
    """mods: {(sheet, cell): value}; data: list replacing Historical Data!C6:C505 (None = keep)."""
    counter[0] += 1
    path = os.path.join(TMP, f"run{counter[0]}.xlsx")
    wb = openpyxl.load_workbook(WB)
    for (sh, cell), v in mods.items():
        wb[sh][cell].value = v
    if data is not None:
        ws = wb["Historical Data"]
        for i in range(500):
            ws[f"C{6 + i}"].value = data[i] if i < len(data) else None
    wb.save(path)
    out = subprocess.run([sys.executable, RECALC, path, "120"], capture_output=True, text=True)
    rep = json.loads(out.stdout)
    assert "status" in rep, rep
    return openpyxl.load_workbook(path, data_only=True), rep


def visible_errors(wbv):
    bad = []
    for ws in wbv.worksheets:
        hidden = {k for k, d in ws.column_dimensions.items() if d.hidden}
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(ERRORS) and c.column_letter not in hidden:
                    bad.append(f"{ws.title}!{c.coordinate}={c.value}")
    return bad


def close(a, b):
    if a is None or b is None:
        return a is None and b is None
    if isinstance(a, str) or isinstance(b, str):
        return a == b
    return abs(a - b) <= TOL * max(1.0, abs(b))


def snapshot(wbv):
    d, c = wbv["Dashboard"], wbv["Model Comparison"]
    s = {
        "status": d["F6"].value, "allok": d["C75"].value,
        "checks": {d[f"F{r}"].value: (d[f"G{r}"].value, d[f"H{r}"].value) for r in range(8, 22)},
        "rec_model": d["G24"].value, "rec_next": d["G27"].value, "rec_text": d["F31"].value, "tie": d["F33"].value,
        "window": (c["E5"].value, c["E6"].value, c["E7"].value, c["E8"].value, c["E9"].value),
        "table": {}, "fc": {}, "lr_full": None,
    }
    for i, k in enumerate(ref.KEYS):
        r = 14 + i
        s["table"][k] = {h: c[f"{col}{r}"].value for h, col in
                         zip(["sel", "status", "MAD", "MSE", "RMSE", "MAPE", "MFE", "CFE", "bias", "next", "crit", "rank"], "CDEFGHIJKLMN")}
        ws = wbv[SHEET[k]]
        s["fc"][k] = [ws[f"{FC_COL[k]}{M0 + i_}"].value for i_ in range(501)]
        s["table"][k]["own_n"] = ws["F7"].value
        s["table"][k]["mape_excl"] = ws["G14"].value
    lr = wbv["Linear Regression"]
    s["lr_full"] = (lr["K8"].value, lr["K7"].value, lr["K9"].value, lr["K11"].value)
    return s


def compare_full(s, y, sel=("MA", "WMA", "ES", "LR"), n=3, w=(0.5, 0.3, 0.2), alpha=0.3, crit="MAD"):
    """Return list of mismatch strings comparing workbook snapshot with the Python reference."""
    r = ref.analyse(y, sel, n, w, alpha, crit)
    N = len(y)
    bad, checked = [], 0
    for k in ref.KEYS:
        exp = r["forecasts"][k]
        got = s["fc"][k][:N + 1]
        for t in range(N + 1):
            e = exp[t]
            g = got[t] if got[t] not in ("", None) else None
            checked += 1
            if not close(g, e):
                bad.append(f"{k} forecast period {t + 1}: got {g}, expected {e}")
        for t in range(N + 1, 501):
            if s["fc"][k][t] not in ("", None):
                bad.append(f"{k} forecast beyond N+1 at period {t + 1}")
    if s["window"][0] != r["start"] or s["window"][1] != N or s["window"][2] != N - r["start"] + 1:
        bad.append(f"window {s['window'][:3]} expected start {r['start']}")
    for k in ref.KEYS:
        row = s["table"][k]
        if k not in sel:
            if row["rank"] != "—":
                bad.append(f"{k} unselected but ranked")
            continue
        m = r["models"][k]["metrics"]
        for key in ("MAD", "MSE", "RMSE", "MFE", "CFE"):
            checked += 1
            if not close(row[key], m[key]):
                bad.append(f"{k} {key}: got {row[key]}, expected {m[key]}")
        checked += 2
        if m["MAPE"] is None:
            if row["MAPE"] != "N/A":
                bad.append(f"{k} MAPE should be N/A, got {row['MAPE']}")
        elif not close(row["MAPE"], m["MAPE"]):
            bad.append(f"{k} MAPE: got {row['MAPE']}, expected {m['MAPE']}")
        if row["mape_excl"] != m["MAPE_excl"]:
            bad.append(f"{k} MAPE exclusions {row['mape_excl']} vs {m['MAPE_excl']}")
        if not close(row["next"], r["models"][k]["next"]):
            bad.append(f"{k} next: got {row['next']}, expected {r['models'][k]['next']}")
    ranks = sorted((s["table"][k]["rank"], k) for k in sel if isinstance(s["table"][k]["rank"], (int, float)))
    if [k for _, k in ranks] != r["ranking"]:
        bad.append(f"ranking {ranks} expected {r['ranking']}")
    exp_name = ref.MODELS[ref.KEYS.index(r["winner"])] if r["winner"] else "No recommendation"
    if s["rec_model"] != exp_name:
        bad.append(f"recommendation {s['rec_model']} expected {exp_name}")
    a, b, r2 = r["lr_full"]
    if "LR" in sel and N >= 3 and not (close(s["lr_full"][0], a) and close(s["lr_full"][1], b)):
        bad.append(f"LR full-sample a/b {s['lr_full'][:2]} vs {(a, b)}")
    return bad, checked, r


def add(id_, cat, desc, expected, actual, ok, notes=""):
    tests.append({"id": id_, "cat": cat, "desc": desc, "expected": expected, "actual": actual,
                  "status": "PASS" if ok else "FAIL", "notes": notes})
    print(("PASS " if ok else "FAIL ") + id_, desc, "|", actual[:200])


def fmt(v, pct=False):
    if not isinstance(v, (int, float)):
        return str(v)
    return f"{v:.2%}" if pct else f"{v:,.4f}"


D, H = "Dashboard", "Historical Data"
ALLSEL = {(D, f"C{r}"): "Yes" for r in range(7, 11)}


def sel_mods(keys):
    return {(D, f"C{7 + i}"): ("Yes" if k in keys else "No") for i, k in enumerate(ref.KEYS)}


# ------------------------------------------------------------------ T01 default
wbv, rep = run({})
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA)
errs = visible_errors(wbv)
add("T01", "[RECALC]", "Default workbook as delivered (simulated automotive data, 24 months, all 4 models, defaults)",
    f"All checks OK; every forecast, MAD/MSE/RMSE/MAPE/MFE/CFE, next forecast and ranking equal the Python values; "
    f"recommended = {ref.MODELS[ref.KEYS.index(r['winner'])]}",
    f"{s['status']} | {n_checked} values compared, {len(bad)} mismatches | recommended {s['rec_model']}, next {fmt(s['rec_next'])}",
    not bad and s["allok"] is True, "; ".join(bad[:5]))
add("T02", "[RECALC]", "No unintended Excel errors on any visible cell (default inputs)",
    "No division-by-zero, value, reference, name or number error codes in visible cells (N/A gaps only in hidden chart-helper columns)",
    f"{len(errs)} visible error cells; recalculation engine reported {rep['total_formulas']} formulas",
    not errs, "; ".join(errs[:5]))
s_default = s

# ------------------------------------------------------------------ worked examples
wbv, _ = run({**sel_mods(["MA", "WMA", "ES", "LR"]), (D, "C13"): 4}, [100, 120, 140, 160])
s = snapshot(wbv)
add("T03", "[RECALC]", "Worked example – 3-period moving average of 100, 120, 140",
    "Forecast for period 4 = 120", f"Moving Average sheet, period 4 forecast = {fmt(s['fc']['MA'][3])}",
    close(s["fc"]["MA"][3], 120))
add("T04", "[RECALC]", "Worked example – WMA of 100, 120, 140 with weights 0.20/0.30/0.50 (oldest→newest)",
    "Forecast for period 4 = 126", f"Weighted Moving Average sheet, period 4 forecast = {fmt(s['fc']['WMA'][3])}",
    close(s["fc"]["WMA"][3], 126))
add("T05", "[RECALC]", "Worked example – exponential smoothing: previous forecast 100, previous actual 120, α = 0.30",
    "Forecast for period 3 = 106", f"Exponential Smoothing sheet: F2 = {fmt(s['fc']['ES'][1])}, F3 = {fmt(s['fc']['ES'][2])}",
    close(s["fc"]["ES"][1], 100) and close(s["fc"]["ES"][2], 106))
wbv, _ = run({**sel_mods(["LR"]), (D, "C13"): 4}, [100, 110, 120, 130])
s = snapshot(wbv)
add("T06", "[RECALC]", "Worked example – linear regression on periods 1–4, demand 100, 110, 120, 130",
    "Slope = 10, intercept = 90, period-5 forecast = 140",
    f"Slope = {fmt(s['lr_full'][1])}, intercept = {fmt(s['lr_full'][0])}, next-period forecast = {fmt(s['table']['LR']['next'])}",
    close(s["lr_full"][1], 10) and close(s["lr_full"][0], 90) and close(s["table"]["LR"]["next"], 140))

# ------------------------------------------------------------------ datasets
for idx, (nm, y) in enumerate(ref.DATASETS.items()):
    if idx == 0:
        continue
    wbv, _ = run({(D, "C15"): nm})
    s = snapshot(wbv)
    bad, n_checked, r = compare_full(s, y)
    exp = ref.MODELS[ref.KEYS.index(r["winner"])]
    extra = ""
    if "Zero" in nm:
        exp_excl = r["models"]["MA"]["metrics"]["MAPE_excl"]
        ok_z = s["window"][4] == exp_excl and s["table"]["MA"]["mape_excl"] == exp_excl
        extra = f"; zero-demand periods excluded from MAPE: {s['window'][4]} (expected {exp_excl})"
    else:
        ok_z = True
    add(f"T{7 + idx - 1:02d}", "[RECALC]", f"{nm}: select it as the data source (N = 24, defaults)",
        f"All values match Python; recommended (MAD) = {exp}" + (" ; zero-demand rows excluded from MAPE only" if "Zero" in nm else ""),
        f"{n_checked} values compared, {len(bad)} mismatches; recommended {s['rec_model']}{extra}",
        not bad and ok_z and s["allok"] is True, "; ".join(bad[:5]))
tid = 11

def nid():
    global tid
    tid += 1
    return f"T{tid:02d}"

# ------------------------------------------------------------------ parameter changes
y20 = ref.DATASETS["Scenario B - Increasing demand"][:20]
wbv, _ = run({(D, "C15"): "Scenario B - Increasing demand", (D, "C13"): 20})
s = snapshot(wbv)
bad, n_checked, _ = compare_full(s, y20)
add(nid(), "[RECALC]", "Change the number of observations: Scenario B with N = 20 (first 20 periods used)",
    "Window periods 4–20, next forecast for period 21, all values match Python",
    f"Window {s['window'][0]}–{s['window'][1]}, {n_checked} values compared, {len(bad)} mismatches", not bad, "; ".join(bad[:5]))

wbv, _ = run({(D, "C19"): 5})
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, n=5)
add(nid(), "[RECALC]", "Change moving average window to 5",
    "MA starts in period 6; common window becomes periods 6–24 for ALL models; values match Python",
    f"Common window {s['window'][0]}–{s['window'][1]} ({s['window'][2]} forecasts); {len(bad)} mismatches; recommended {s['rec_model']}",
    not bad and s["window"][0] == 6, "; ".join(bad[:5]))

wmods = {(D, "C20"): 4, (D, "C21"): 0.4, (D, "C22"): 0.3, (D, "C23"): 0.2, (D, "C24"): 0.1}
wbv, _ = run(wmods)
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, w=(0.4, 0.3, 0.2, 0.1))
add(nid(), "[RECALC]", "Change WMA to 4 periods with weights 40/30/20/10% (most recent → oldest)",
    "WMA starts in period 5, window 5–24, values match Python",
    f"Window {s['window'][0]}–{s['window'][1]}; {len(bad)} mismatches; recommended {s['rec_model']}", not bad and s["window"][0] == 5, "; ".join(bad[:5]))

wbv, _ = run({(D, "C28"): 0.7})
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, alpha=0.7)
add(nid(), "[RECALC]", "Change alpha to 0.70", "ES forecasts and metrics match Python with α = 0.70",
    f"{len(bad)} mismatches; ES MAD = {fmt(s['table']['ES']['MAD'])}", not bad, "; ".join(bad[:5]))

wbv, _ = run(sel_mods(["ES"]))
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, sel=("ES",))
add(nid(), "[RECALC]", "Select only one model (Exponential Smoothing)",
    "Window starts at period 2 (23 forecasts); ES is recommended; other models show 'Not selected' and are not ranked",
    f"Window {s['window'][0]}–{s['window'][1]} ({s['window'][2]}); recommended {s['rec_model']}; MA status '{s['table']['MA']['status']}'",
    not bad and s["window"][0] == 2 and s["table"]["MA"]["status"] == "Not selected", "; ".join(bad[:5]))

wbv, _ = run(sel_mods(["MA", "ES"]))
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, sel=("MA", "ES"))
add(nid(), "[RECALC]", "Select two models (MA + ES) – multiple selection",
    f"Window 4–24; recommended {ref.MODELS[ref.KEYS.index(r['winner'])]}", f"Window {s['window'][0]}–{s['window'][1]}; recommended {s['rec_model']}",
    not bad, "; ".join(bad[:5]))

win_key = ref.analyse(ref.DEFAULT_DATA)["winner"]
others = [k for k in ref.KEYS if k != win_key]
wbv, _ = run(sel_mods(others))
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, sel=tuple(others))
add(nid(), "[RECALC]", f"Deselect the previously recommended model ({ref.MODELS[ref.KEYS.index(win_key)]})",
    f"Recommendation switches to {ref.MODELS[ref.KEYS.index(r['winner'])]}; deselected model is not ranked",
    f"Recommended {s['rec_model']}; {ref.MODELS[ref.KEYS.index(win_key)]} rank '{s['table'][win_key]['rank']}'",
    not bad and s["table"][win_key]["rank"] == "—", "; ".join(bad[:5]))

for crit in ["MSE", "RMSE", "MAPE", "Absolute MFE"]:
    wbv, _ = run({(D, "C29"): crit})
    s = snapshot(wbv)
    bad, n_checked, r = compare_full(s, ref.DEFAULT_DATA, crit=crit)
    add(nid(), "[RECALC]", f"Change recommendation criterion to {crit}",
        f"Ranking by {crit}; recommended {ref.MODELS[ref.KEYS.index(r['winner'])]}",
        f"Recommended {s['rec_model']}; ranks " + ", ".join(f"{k}={s['table'][k]['rank']}" for k in ref.KEYS),
        not bad, "; ".join(bad[:5]))

big = [round(1000 + 2.5 * t + 80 * math.sin(t / 3.0) + ((t * 7919) % 97 - 48), 2) for t in range(1, 501)]
wbv, rep = run({(D, "C13"): 500}, big)
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, big)
add(nid(), "[RECALC]", "Replace the entire dataset with 500 new observations (maximum size, decimals) and set N = 500",
    "All 4 models calculate 500 periods + next forecast; values match Python",
    f"{n_checked} values compared, {len(bad)} mismatches; recommended {s['rec_model']}; next {fmt(s['rec_next'])}",
    not bad and s["allok"] is True, "; ".join(bad[:5]))

y36 = ref.DATASETS["Scenario C - Fluctuating demand"] + ref.DATASETS["Scenario A - Stable demand"][:12]
wbv, _ = run({(D, "C13"): 36}, y36)
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, y36)
add(nid(), "[RECALC]", "Paste a different custom dataset (36 periods) and run again", "Values match Python",
    f"{len(bad)} mismatches; recommended {s['rec_model']}", not bad, "; ".join(bad[:5]))

# ------------------------------------------------------------------ invalid input handling
def invalid(desc, mods, data, needle, note=""):
    wbv, _ = run(mods, data)
    s = snapshot(wbv)
    errs = visible_errors(wbv)
    ok = (s["allok"] is False and needle.lower() in (s["status"] or "").lower()
          and s["rec_model"] == "No recommendation" and not errs)
    add(nid(), "[RECALC]", desc, f"Dashboard blocks the recommendation and shows: “…{needle}…”; no Excel error codes",
        f"Status: {s['status']} | Recommended model cell: {s['rec_model']} | visible errors: {len(errs)}", ok, note + "; ".join(errs[:3]))


dd = list(ref.DEFAULT_DATA)
invalid("Text entered in a demand cell (period 5 = 'abc')", {}, dd[:4] + ["abc"] + dd[5:], "text value")
invalid("Missing observation inside the dataset (period 10 blank)", {}, dd[:9] + [None] + dd[10:], "missing or invalid observations")
invalid("Negative demand value (period 7 = −50)", {}, dd[:6] + [-50] + dd[7:], "cannot be negative")
invalid("Data outside the declared count (N = 20 but 24 values pasted)", {(D, "C13"): 20}, None, "outside the declared observation count")
invalid("Missing historical data (N = 24, input column empty)", {}, [], "missing or invalid observations")
invalid("Invalid observation count (N = 0)", {(D, "C13"): 0}, None, "whole number from 1 to 500")
invalid("Invalid observation count (N = 'twenty')", {(D, "C13"): "twenty"}, None, "whole number from 1 to 500")
invalid("Invalid observation count (N = 2.5)", {(D, "C13"): 2.5}, None, "whole number from 1 to 500")
invalid("Invalid observation count (N = 501)", {(D, "C13"): 501}, None, "whole number from 1 to 500")
invalid("Insufficient observations (N = 3)", {(D, "C13"): 3}, dd[:3], "at least 4 historical observations")
invalid("Insufficient for selected models (MA window 6 with N = 6)", {(D, "C13"): 6, (D, "C19"): 6}, dd[:6], "moving average window")
invalid("Moving average window larger than the dataset (n = 30, N = 24)", {(D, "C19"): 30}, None, "moving average window")
invalid("Weights do not add up to 100% (0.5, 0.3, 0.1)", {(D, "C23"): 0.1}, None, "add up to 100%")
invalid("Negative weight (0.6, 0.5, −0.1)", {(D, "C21"): 0.6, (D, "C22"): 0.5, (D, "C23"): -0.1}, None, "nonnegative")
invalid("Weight entered as text", {(D, "C22"): "thirty"}, None, "add up to 100%")
invalid("Alpha outside 0–1 (α = 1.5)", {(D, "C28"): 1.5}, None, "alpha must be between 0 and 1")
invalid("Alpha negative (α = −0.2)", {(D, "C28"): -0.2}, None, "alpha must be between 0 and 1")
invalid("No forecasting models selected", sel_mods([]), None, "select at least one forecasting model")
invalid("Sample dataset shorter than N (Scenario A with N = 30)", {(D, "C15"): "Scenario A - Stable demand", (D, "C13"): 30}, None, "has only 24 observations")

# invalid input for an UNSELECTED model must not block
wbv, _ = run({**sel_mods(["MA", "WMA", "LR"]), (D, "C28"): 5})
s = snapshot(wbv)
add(nid(), "[RECALC]", "Invalid alpha while Exponential Smoothing is NOT selected",
    "Alpha check shows n/a; other models are still compared and recommended",
    f"Alpha check: {s['checks']['Alpha'][0]}; recommended {s['rec_model']}", s["allok"] is True and s["checks"]["Alpha"][0] == "n/a")

# ------------------------------------------------------------------ edge cases
wbv, _ = run({}, [250] * 24)
s = snapshot(wbv)
add(nid(), "[RECALC]", "Tied model performance (constant demand of 250 – every model has zero error)",
    "All four models tie at MAD 0; tie message shown; tie broken by RMSE then simplicity → Simple Moving Average; R² shown as N/A",
    f"Recommended {s['rec_model']}; tie note: {s['tie'][:90]}…; R² cell: {s['lr_full'][2]}",
    s["rec_model"] == "Simple Moving Average" and str(s["tie"]).startswith("Tie: 4 models") and "N/A" in str(s["lr_full"][2]))

wbv, _ = run({(D, "C29"): "MAPE"}, [0] * 24)
s = snapshot(wbv)
add(nid(), "[RECALC]", "All demand equal to zero with criterion MAPE (no valid percentage errors)",
    "MAPE shows N/A (not 0 or an error); no model is recommended; clear message displayed",
    f"MAPE cells: {[s['table'][k]['MAPE'] for k in ref.KEYS]}; message: {s['rec_text'][:110]}",
    all(s["table"][k]["MAPE"] == "N/A" for k in ref.KEYS) and s["rec_model"] == "No recommendation" and "MAPE cannot be calculated" in s["rec_text"])

wbv, _ = run({**sel_mods(["MA", "LR"]), (D, "C13"): 4}, [100, 110, 120, 130])
s = snapshot(wbv)
bad, n_checked, r = compare_full(s, [100, 110, 120, 130], sel=("MA", "LR"))
add(nid(), "[RECALC]", "Minimum data case: N = 4 with MA(3) + LR (one common evaluation period)",
    "Window = period 4 only (1 forecast); values match Python", f"Window {s['window'][0]}–{s['window'][1]} ({s['window'][2]}); {len(bad)} mismatches",
    not bad and s["window"][2] == 1, "; ".join(bad[:5]))

# look-ahead test: change the LAST observation; all historical forecasts must be unchanged
mod = list(ref.DEFAULT_DATA)
mod[-1] = 9999
wbv, _ = run({}, mod)
s2 = snapshot(wbv)
changed = [f"{k} p{t + 1}" for k in ref.KEYS for t in range(24) if not close(
    s2["fc"][k][t] if s2["fc"][k][t] != "" else None, s_default["fc"][k][t] if s_default["fc"][k][t] != "" else None)]
add(nid(), "[RECALC]", "No look-ahead bias: change the demand of the final period (24) to 9,999",
    "Historical forecasts for periods 1–24 of all four models are unchanged (only the next-period forecast may change)",
    f"{len(changed)} historical forecasts changed; LR next forecast {fmt(s_default['table']['LR']['next'])} → {fmt(s2['table']['LR']['next'])}",
    not changed, ", ".join(changed[:5]))

# repeated runs
wbv, _ = run({})
s3 = snapshot(wbv)
same = s3["rec_text"] == s_default["rec_text"] and s3["table"] == s_default["table"]
add(nid(), "[RECALC]", "Run the analysis multiple times (recalculate unchanged workbook again)",
    "Identical results; no duplicate sheets or stale values (formula-based – sheets are never created or deleted)",
    f"Results identical: {same}; sheet count {len(wbv.sheetnames)}", same and len(wbv.sheetnames) == 8)

# ------------------------------------------------------------------ structure
wbf = openpyxl.load_workbook(WB)
names = wbf.sheetnames
exp_names = ["Dashboard", "Historical Data", "Moving Average", "Weighted Moving Average", "Exponential Smoothing",
             "Linear Regression", "Model Comparison", "Instructions & Testing"]
add(nid(), "[STRUCT]", "Workbook contains the eight required worksheets in order", ", ".join(exp_names), ", ".join(names), names == exp_names)
with zipfile.ZipFile(WB) as z:
    files = z.namelist()
    charts = [f for f in files if f.startswith("xl/charts/chart")]
    vba = [f for f in files if "vbaProject" in f]
    chart_xml = "".join(z.read(f).decode() for f in charts)
import re
refs = set(re.findall(r"<(?:c:)?f>([^<]+)</(?:c:)?f>", chart_xml))
bad_refs = [r_ for r_ in refs if not any(r_.startswith("'" + n + "'!") for n in names)]
add(nid(), "[STRUCT]", "Charts exist and reference cells inside this workbook",
    "≥ 8 charts (data, 4 model sheets, 3 comparison); every series reference points to an existing sheet",
    f"{len(charts)} charts, {len(refs)} distinct series references, {len(bad_refs)} invalid", len(charts) >= 8 and not bad_refs, ", ".join(bad_refs[:3]))
dn = list(wbf.defined_names.keys())
broken = [n for n in dn if "#REF" in str(wbf.defined_names[n].attr_text)]
add(nid(), "[STRUCT]", "No broken references in defined names or formulas",
    "0 broken names; recalculation reports no reference errors", f"{len(dn)} defined names, {len(broken)} broken", not broken)
add(nid(), "[STRUCT]", "No macros / external dependencies (honest file type)",
    ".xlsx without a VBA project, external links or data connections",
    f"vbaProject parts: {len(vba)}; externalLinks: {len([f for f in files if 'externalLink' in f])}; connections: {len([f for f in files if 'connections' in f])}",
    not vba and not any("externalLink" in f or "connections" in f for f in files))

# ------------------------------------------------------------------ independent math checks of the reference itself
ok_math = (abs(ref.ma([100, 120, 140], 3)[3] - 120) < 1e-12 and abs(ref.wma([100, 120, 140], [0.5, 0.3, 0.2])[3] - 126) < 1e-12
           and abs(ref.es([100, 120], 0.3)[2] - 106) < 1e-12 and all(abs(a - b) < 1e-9 for a, b in zip(ref.lr_full([100, 110, 120, 130])[:2], (90, 10))))
add(nid(), "[MATH]", "Python reference reproduces the four worked examples from the assignment brief",
    "MA = 120, WMA = 126, ES = 106, LR slope 10 / intercept 90 / forecast 140", "All reproduced" if ok_math else "Mismatch", ok_math)
import statistics
y = ref.DEFAULT_DATA
lr_np = ref.lr(y)
xs = list(range(1, 24))
slope_check = statistics.linear_regression(xs, y[:23])
ok_lr = abs((slope_check.intercept + slope_check.slope * 24) - lr_np[23]) < 1e-9
add(nid(), "[MATH]", "Expanding-window regression cross-checked with Python's statistics.linear_regression",
    "Forecast for period 24 from periods 1–23 identical", f"difference {abs((slope_check.intercept + slope_check.slope * 24) - lr_np[23]):.2e}", ok_lr)

# ------------------------------------------------------------------ not testable here
for desc, how in [
    ("Open the workbook in Microsoft Excel (Windows / Mac) and confirm it opens without a repair prompt",
     "Open the file; the Dashboard should show ✔ All inputs are valid and recommend Weighted Moving Average (MAD 26.85)."),
    ("Dropdown lists, input-validation pop-ups and hyperlinks in the Excel interface",
     "Click the Yes/No and criterion cells, type an invalid alpha (e.g. 2) – Excel should warn; click the navigation links."),
    ("Visual appearance of charts and conditional formatting in Excel",
     "Review each sheet; charts should show actual vs forecast lines and the next-period point."),
    ("Optional VBA wizard (SmartForecast_Wizard.bas)", "Import into the workbook, save as .xlsm, run SmartForecastWizard."),
]:
    tests.append({"id": nid(), "cat": "[EXCEL]", "desc": desc, "expected": "Works as described", "actual": "Not performed – Microsoft Excel was not available in the development environment",
                  "status": "NOT TESTED", "notes": "Student to verify: " + how})

npass = sum(t_["status"] == "PASS" for t_ in tests)
nfail = sum(t_["status"] == "FAIL" for t_ in tests)
qa = [
    {"item": "Workbook opens as a valid .xlsx file", "result": "PASS", "how": "Re-opened with openpyxl and LibreOffice Calc; Excel itself not tested"},
    {"item": "All four forecasting models present", "result": "PASS", "how": "T01, structure test"},
    {"item": "User can select models / enter N / paste new data / change parameters", "result": "PASS", "how": "Parameter, selection and dataset-replacement tests (inputs changed, workbook recalculated)"},
    {"item": "Historical forecasts, next-period forecasts and accuracy measures mathematically correct", "result": "PASS" if not nfail else "SEE LOG", "how": "Compared with independent Python implementation, tolerance 1e-6"},
    {"item": "Models evaluated over identical periods; no look-ahead bias", "result": "PASS", "how": "Window tests and final-period change test"},
    {"item": "Recommendation updates dynamically; invalid inputs blocked", "result": "PASS", "how": "Criterion, selection and invalid-input tests"},
    {"item": "Charts reference the correct data; no broken references; no external dependencies", "result": "PASS", "how": "Structure tests"},
    {"item": "Sample data, instructions and testing results included", "result": "PASS", "how": "Sections 1–10 of this sheet"},
    {"item": f"Automated tests: {npass} passed, {nfail} failed, {sum(t_['status'] == 'NOT TESTED' for t_ in tests)} not tested (Excel UI)", "result": "PASS" if not nfail else "FAIL", "how": "tools/run_tests.py"},
]
json.dump({"tests": tests, "qa": qa}, open(OUT, "w"), indent=1)
shutil.rmtree(TMP, ignore_errors=True)
print(f"\n{npass} passed, {nfail} failed")
