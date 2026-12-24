"""Is the Hy-Vee drop more than luck, and what comes next? Called by run_analysis.py."""
import numpy as np
import pandas as pd

DRAWS = 10_000


def share_change(stores, now, before, all_now, all_before):
    t = stores[[now, before, all_now, all_before]].sum()
    return t[now] / t[all_now] - t[before] / t[all_before]


def bootstrap(stores, cols, seed=1):
    """Redraw the stores with replacement many times. If luck in a few stores made the drop, the range includes zero."""
    a, rng = stores[list(cols)].to_numpy(float), np.random.default_rng(seed)
    w = rng.multinomial(len(a), np.full(len(a), 1 / len(a)), DRAWS) @ a
    return w[:, 0] / w[:, 2] - w[:, 1] / w[:, 3]


def luck(stores):
    rows = []
    for period, cols in (("Quarter", ("beam_now", "beam_before", "all_now", "all_before")),
                         ("Last 12 months", ("beam_year_now", "beam_year_before", "all_year_now", "all_year_before"))):
        hv, ot = stores[stores.is_hyvee], stores[~stores.is_hyvee]
        d = {"Hy-Vee": bootstrap(hv, cols), "Everyone else": bootstrap(ot, cols, 2)}
        point = {"Hy-Vee": share_change(hv, *cols), "Everyone else": share_change(ot, *cols)}
        d["Difference"], point["Difference"] = d["Hy-Vee"] - d["Everyone else"], point["Hy-Vee"] - point["Everyone else"]
        for k in d:
            lo, hi = np.percentile(d[k], [2.5, 97.5])
            rows.append({"period": period, "group": k, "change": point[k], "low": lo, "high": hi, "share_of_draws_below_zero": (d[k] < 0).mean()})
    return pd.DataFrame(rows)


METHODS = {"Same as last year": 0, "Growth of the last quarter": 1, "Growth of the last 2 quarters": 2, "Growth of the last 4 quarters": 4}


def forecast(y, last, ahead, k):
    """Last year's quarter times the recent yearly growth, measured over k quarters. Uses nothing after position `last`."""
    base = y[last + ahead - 4]
    return base * (sum(y[last - k + 1:last + 1]) / sum(y[last - k - 3:last - 3]) if k else 1)


def backtest(y, first=7):
    return pd.DataFrame([{"method": m, "ahead": h, "last_known": o, "target": o + h, "actual": y[o + h], "forecast": forecast(y, o, h, k)}
                         for m, k in METHODS.items() for h in (1, 2) for o in range(first, len(y) - h)]).assign(
        error=lambda d: d.forecast / d.actual - 1)
