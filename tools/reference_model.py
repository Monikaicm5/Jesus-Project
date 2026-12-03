"""
Independent reference implementation of the SmartForecast models (plain Python, no Excel).

Used to verify the workbook's formulas: every number here is computed from first
principles and compared with the values the workbook produces after recalculation.
"""
import math
import random

MODELS = ["Simple Moving Average", "Weighted Moving Average", "Exponential Smoothing", "Linear Regression"]
KEYS = ["MA", "WMA", "ES", "LR"]
CRITERIA = ["MAD", "MSE", "RMSE", "MAPE", "Absolute MFE"]


# ---------------------------------------------------------------- datasets (all simulated)
def _datasets():
    rnd = random.Random(3506)
    seas = [0.92, 0.90, 1.00, 1.05, 1.08, 1.10, 1.06, 1.04, 0.98, 0.97, 0.95, 0.95]
    default = [round((420 + 4 * t) * seas[(t - 1) % 12] + rnd.gauss(0, 14)) for t in range(1, 25)]
    stable = [round(500 + rnd.gauss(0, 12)) for _ in range(24)]
    increasing = [round(300 + 11 * t + rnd.gauss(0, 15)) for t in range(1, 25)]
    fluct = [round(450 + rnd.choice([-1, 1]) * rnd.uniform(40, 160)) for _ in range(24)]
    decreasing = [round(820 - 14 * t + rnd.gauss(0, 15)) for t in range(1, 25)]
    zero = [6, 4, 0, 7, 5, 0, 3, 8, 0, 6, 9, 4, 0, 5, 7, 3, 0, 6, 8, 5, 0, 4, 7, 6]
    return {
        "Sample - Automotive parts (default)": default,
        "Scenario A - Stable demand": stable,
        "Scenario B - Increasing demand": increasing,
        "Scenario C - Fluctuating demand": fluct,
        "Scenario D - Decreasing demand": decreasing,
        "Edge case - Zero demand": zero,
    }


DATASETS = _datasets()
DEFAULT_DATA = DATASETS["Sample - Automotive parts (default)"]


# ---------------------------------------------------------------- forecasts (index 0 = period 1)
def ma(y, n):
    N = len(y)
    return [None if t <= n else sum(y[t - 1 - n:t - 1]) / n for t in range(1, N + 2)]


def wma(y, weights_recent_first):
    k = len(weights_recent_first)
    N = len(y)
    out = []
    for t in range(1, N + 2):
        if t <= k:
            out.append(None)
        else:
            out.append(sum(weights_recent_first[j] * y[t - 2 - j] for j in range(k)))
    return out


def es(y, alpha):
    N = len(y)
    out = [None]
    f = None
    for t in range(2, N + 2):
        f = y[0] if t == 2 else f + alpha * (y[t - 2] - f)
        out.append(f)
    return out


def _ols(xs, ys):
    n = len(xs)
    mx, my = sum(xs) / n, sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    sxy = sum((x - mx) * (v - my) for x, v in zip(xs, ys))
    b = sxy / sxx
    return my - b * mx, b


def lr(y):
    """Expanding-window one-step-ahead: forecast for period t uses periods 1..t-1 only."""
    N = len(y)
    out = []
    for t in range(1, N + 2):
        if t < 3:
            out.append(None)
        else:
            a, b = _ols(list(range(1, t)), y[:t - 1])
            out.append(a + b * t)
    return out


def lr_full(y):
    xs = list(range(1, len(y) + 1))
    a, b = _ols(xs, y)
    my = sum(y) / len(y)
    sst = sum((v - my) ** 2 for v in y)
    sse = sum((v - (a + b * x)) ** 2 for x, v in zip(xs, y))
    r2 = None if sst == 0 else 1 - sse / sst
    return a, b, r2


# ---------------------------------------------------------------- accuracy
def metrics(y, f, start=1):
    errs, apes = [], []
    for t in range(start, len(y) + 1):
        if f[t - 1] is None:
            continue
        e = y[t - 1] - f[t - 1]
        errs.append(e)
        if y[t - 1] != 0:
            apes.append(abs(e) / y[t - 1])
    n = len(errs)
    if n == 0:
        return None
    mse = sum(e * e for e in errs) / n
    return {
        "n": n, "CFE": sum(errs), "MFE": sum(errs) / n, "MAD": sum(abs(e) for e in errs) / n,
        "MSE": mse, "RMSE": math.sqrt(mse),
        "MAPE": (sum(apes) / len(apes)) if apes else None, "MAPE_n": len(apes), "MAPE_excl": n - len(apes),
    }


def analyse(y, selected=("MA", "WMA", "ES", "LR"), n=3, weights=(0.5, 0.3, 0.2), alpha=0.3, criterion="MAD"):
    fc = {"MA": ma(y, n), "WMA": wma(y, list(weights)), "ES": es(y, alpha), "LR": lr(y)}
    starts = {"MA": n + 1, "WMA": len(weights) + 1, "ES": 2, "LR": 3}
    S = max(starts[k] for k in selected)
    res = {"forecasts": fc, "start": S, "N": len(y), "models": {}}
    for k in KEYS:
        m = metrics(y, fc[k], S)
        res["models"][k] = {"metrics": m, "next": fc[k][len(y)], "own": metrics(y, fc[k], 1)}

    def crit_val(m):
        if m is None:
            return None
        return {"MAD": m["MAD"], "MSE": m["MSE"], "RMSE": m["RMSE"], "MAPE": m["MAPE"],
                "Absolute MFE": abs(m["MFE"])}[criterion]

    cand = []
    for order, k in enumerate(KEYS):
        if k not in selected:
            continue
        m = res["models"][k]["metrics"]
        v = crit_val(m)
        if v is None:
            continue
        sec = m["RMSE"] if criterion == "MAD" else m["MAD"]
        cand.append((round(v, 6), round(sec, 6), order, k, v))
    cand.sort()
    res["ranking"] = [c[3] for c in cand]
    res["winner"] = cand[0][3] if cand else None
    res["winner_value"] = cand[0][4] if cand else None
    res["lr_full"] = lr_full(y)
    return res
