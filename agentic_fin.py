#!/usr/bin/env python3
"""
RA-XAgent: Explainable and Risk-Aware Agentic AI for Financial Decision Support
Evidence from NIFTY 50 and S&P 500.

Usage
  python agentic_fin.py              # real data (Yahoo Finance via yfinance), writes results/ and figures/
  python agentic_fin.py --synthetic  # pipeline smoke test ONLY - numbers must never go in the paper
Then
  python build_paper.py              # fills every [KEY] in the manuscript with results/results.json
"""
import argparse, json, os, warnings
import numpy as np, pandas as pd
from scipy.stats import chi2, spearmanr
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import HistGradientBoostingClassifier, HistGradientBoostingRegressor
from sklearn.neural_network import MLPClassifier
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import make_pipeline
from sklearn.isotonic import IsotonicRegression
from sklearn.metrics import roc_auc_score, accuracy_score, brier_score_loss, f1_score

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
RES, FIG, DATA = (os.path.join(HERE, d) for d in ("results", "figures", "data"))
for d in (RES, FIG, DATA):
    os.makedirs(d, exist_ok=True)

SEED = 42
MARKETS = {"N": dict(name="NIFTY 50", px="^NSEI", vix="^INDIAVIX", cost=0.0010),
           "S": dict(name="S&P 500", px="^GSPC", vix="^VIX", cost=0.0005)}
START, END, VAL_START, TEST_START = "2008-01-01", "2026-11-28", "2011-01-01", "2015-01-01"
TEST_END, HOLD_START = "2025-12-31", "2025-12-31"   # test: decisions before 31 Dec 2025; hold-out: decisions from 31 Dec 2025 (returns in 2026)
RETRAIN, CAL_FRAC = 63, 0.20          # quarterly re-training, last 20% of window for calibration
GATE = 0.02                            # confidence gate (selected on validation period)
TARGET_VOL = 0.15                      # annualised volatility budget (selected on validation period)
GRID = [(sv, g) for sv in (0.12, 0.15, 0.20) for g in (0.00, 0.02, 0.04)]   # pre-declared governor grid
COOLDOWN = 21                          # days the drawdown breaker stays on once triggered
VAR_LIMIT = -0.025                     # one-day 95% VaR limit (simple return)
DD_LIMIT = 0.15                        # drawdown circuit breaker trigger
AGREE_MIN = 0.0                        # cosine agreement of GBM vs MLP attributions
FEATS = ["ret_1", "ret_2", "ret_5", "mom_21", "mom_63", "rvol_21", "rvol_ratio", "rsi_14",
         "ma_50_200", "z_21", "dd_252", "vix", "vix_chg_5"]
STRESS = {"COVID": ("2020-02-15", "2020-04-30"), "Y2022": ("2022-01-01", "2022-10-31")}
R = {}                                 # flat key -> formatted string (placeholders in manuscript)


def put(k, v, f="{:.3f}"):
    R[k] = f.format(v) if isinstance(v, (float, np.floating, int, np.integer)) else str(v)


# ----------------------------------------------------------------------------- data
def load_real(key, m):
    path = os.path.join(DATA, f"{key}.csv")
    if os.path.exists(path):
        return pd.read_csv(path, index_col=0, parse_dates=True)
    import yfinance as yf
    px = yf.download(m["px"], start=START, end=END, auto_adjust=True, progress=False)["Close"].squeeze()
    vx = yf.download(m["vix"], start=START, end=END, auto_adjust=True, progress=False)["Close"].squeeze()
    df = pd.DataFrame({"close": px}).join(pd.DataFrame({"vix": vx}), how="left").dropna(subset=["close"])
    df.to_csv(path)
    return df


def load_synthetic(key):
    rng = np.random.default_rng(1 if key == "N" else 2)
    idx = pd.bdate_range(START, END)
    n, reg, sig = len(idx), 0, []
    for _ in range(n):
        reg = reg if rng.random() > 0.01 else 1 - reg
        sig.append(0.008 if reg == 0 else 0.022)
    sig = np.array(sig)
    r = 0.0003 + sig * rng.standard_t(5, n) / np.sqrt(5 / 3)
    close = 100 * np.exp(np.cumsum(r))
    return pd.DataFrame({"close": close, "vix": sig * np.sqrt(252) * 100 * (1 + 0.1 * rng.standard_normal(n))}, index=idx)


def features(df):
    c = df["close"]; r = np.log(c).diff()
    vix_src = "implied (VIX index)"
    if df["vix"].isna().mean() > 0.20:          # India VIX gaps on Yahoo -> realised-vol proxy
        df = df.assign(vix=r.rolling(21).std() * np.sqrt(252) * 100); vix_src = "realised-volatility proxy"
    v = df["vix"].ffill()
    f = pd.DataFrame(index=df.index)
    f["ret_1"], f["ret_2"], f["ret_5"] = r, r.shift(1), r.rolling(5).sum()
    f["mom_21"], f["mom_63"] = c.pct_change(21), c.pct_change(63)
    f["rvol_21"] = r.rolling(21).std() * np.sqrt(252)
    f["rvol_ratio"] = r.rolling(5).std() / r.rolling(63).std()
    d = c.diff(); up = d.clip(lower=0).rolling(14).mean(); dn = (-d.clip(upper=0)).rolling(14).mean()
    f["rsi_14"] = 100 - 100 / (1 + up / dn)
    f["ma_50_200"] = c.rolling(50).mean() / c.rolling(200).mean() - 1
    f["z_21"] = (c - c.rolling(21).mean()) / c.rolling(21).std()
    f["dd_252"] = c / c.rolling(252).max() - 1
    f["vix"], f["vix_chg_5"] = v, np.log(v).diff(5)
    f["ewma_vol"] = np.sqrt((r ** 2).ewm(alpha=0.06).mean() * 252)   # RiskMetrics lambda = 0.94
    f["y_ret"] = np.exp(r.shift(-1)) - 1                                 # next-day simple return
    f = f.replace([np.inf, -np.inf], np.nan).dropna()
    f["y"] = (f["y_ret"] > 0).astype(int)
    return f, vix_src


# ----------------------------------------------------------------------------- agents
def forecast_models():
    return {"LR": make_pipeline(StandardScaler(), LogisticRegression(C=0.5, max_iter=2000)),
            "GBM": HistGradientBoostingClassifier(max_depth=3, learning_rate=0.05, max_iter=200,
                                                  l2_regularization=1.0, random_state=SEED),
            "MLP": make_pipeline(StandardScaler(), MLPClassifier(hidden_layer_sizes=(32, 16), alpha=1e-3,
                                 early_stopping=True, max_iter=400, random_state=SEED))}


def occlusion(model, X, base):
    """Local attribution a_j(x) = p(x) - p(x with x_j := training median)."""
    p = model.predict_proba(X)[:, 1]
    A = np.zeros_like(X, dtype=float)
    for j in range(X.shape[1]):
        Xj = X.copy(); Xj[:, j] = base[j]
        A[:, j] = p - model.predict_proba(Xj)[:, 1]
    return A


def walk_forward(f):
    test_idx = np.where(f.index >= VAL_START)[0]
    out, imp_windows = [], []
    X_all, y_all = f[FEATS].values, f["y"].values
    for s in range(test_idx[0], len(f), RETRAIN):
        e = min(s + RETRAIN, len(f))
        ntr = int(s * (1 - CAL_FRAC))
        Xtr, ytr, Xca, yca, Xte = X_all[:ntr], y_all[:ntr], X_all[ntr:s], y_all[ntr:s], X_all[s:e]
        base = np.median(Xtr, axis=0)
        ms = forecast_models(); P, Pc, A = {}, {}, {}
        for k, m in ms.items():
            m.fit(Xtr, ytr)
            P[k], Pc[k] = m.predict_proba(Xte)[:, 1], m.predict_proba(Xca)[:, 1]
            A[k] = occlusion(m, Xte, base)
        ens, ens_ca = np.mean([P[k] for k in ms], 0), np.mean([Pc[k] for k in ms], 0)
        iso = IsotonicRegression(out_of_bounds="clip", y_min=0.01, y_max=0.99).fit(ens_ca, yca)
        q = HistGradientBoostingRegressor(loss="quantile", quantile=0.05, max_depth=3, max_iter=200,
                                          learning_rate=0.05, random_state=SEED)
        yr = f["y_ret"].values
        q.fit(X_all[:ntr], yr[:ntr])                     # proper training part
        E = q.predict(Xca) - yr[ntr:s]                    # conformity scores on calibration block
        c_adj = np.quantile(E, 0.95)                      # one-sided CQR correction
        A_ens = np.mean([A[k] for k in ms], 0)
        g, mlp = A["GBM"], A["MLP"]
        cos = (g * mlp).sum(1) / (np.linalg.norm(g, axis=1) * np.linalg.norm(mlp, axis=1) + 1e-12)
        # faithfulness: delete top-3 vs random-3 attributed features (ensemble)
        rng = np.random.default_rng(s)
        dtop, drnd = [], []
        for i in range(len(Xte)):
            for sel, store in ((np.argsort(-np.abs(A_ens[i]))[:3], dtop), (rng.choice(len(FEATS), 3, replace=False), drnd)):
                x = Xte[i:i + 1].copy(); x[0, sel] = base[sel]
                store.append(abs(ens[i] - np.mean([ms[k].predict_proba(x)[0, 1] for k in ms])))
        imp_windows.append(np.abs(A_ens).mean(0))
        blk = pd.DataFrame({"p_LR": P["LR"], "p_GBM": P["GBM"], "p_MLP": P["MLP"], "p_ens": ens,
                            "p_cal": iso.predict(ens), "var95_raw": q.predict(Xte), "var95": q.predict(Xte) - c_adj, "agree": cos,
                            "dtop": dtop, "drnd": drnd}, index=f.index[s:e])
        for j, c in enumerate(FEATS):
            blk["a_" + c] = A_ens[:, j]
        out.append(blk)
    return pd.concat(out), np.array(imp_windows)


def governor(t, risk=True, xai=True, gate=True, cal=True, tv=None, g=None, vl=None):
    """Risk overlay: invested by default; a forecast may cut exposure only if it is confidently bearish
    (calibrated P(up) < 0.5 - gamma) AND the GBM/MLP rationales agree (kappa >= kappa_min)."""
    tv = TARGET_VOL if tv is None else tv; g = GATE if g is None else g; vl = VAR_LIMIT if vl is None else vl
    p = t["p_cal"] if cal else t["p_ens"]
    bear = p < 0.5 - (g if gate else 0.0)
    if xai:
        bear &= t["agree"] >= AGREE_MIN
    pos = np.where(bear, 0.5, 1.0)
    if risk:
        pos = pos * np.minimum(1.0, tv / t["ewma_vol"])
        pos = pos * np.where(t["var95"] < vl, 0.5, 1.0)
    return np.asarray(pos, float)


def backtest(pos, ret, cost, dd_breaker=False):
    pos, ret = np.asarray(pos, float), np.asarray(ret, float)
    eq, peak, cool, used, pnl = 1.0, 1.0, 0, np.zeros_like(pos), np.zeros_like(pos)
    prev = 0.0
    for i in range(len(pos)):
        if dd_breaker and cool == 0 and 1 - eq / peak > DD_LIMIT:
            cool = COOLDOWN; peak = eq                    # trigger, then reset the reference peak
        w = pos[i] * (0.5 if cool > 0 else 1.0)
        cool = max(cool - 1, 0)
        pnl[i] = w * ret[i] - cost * abs(w - prev)
        used[i], prev = w, w
        eq *= 1 + pnl[i]; peak = max(peak, eq)
    return pnl, used


def perf(pnl, used):
    eqc = np.cumprod(1 + pnl); n = len(pnl) / 252
    cagr = eqc[-1] ** (1 / n) - 1; vol = pnl.std() * np.sqrt(252)
    sr = pnl.mean() / (pnl.std() + 1e-12) * np.sqrt(252)
    dn = pnl[pnl < 0].std() * np.sqrt(252)
    mdd = (1 - eqc / np.maximum.accumulate(eqc)).max()
    cvar = pnl[pnl <= np.quantile(pnl, 0.05)].mean()
    to = np.abs(np.diff(np.r_[0, used])).sum() / n
    return dict(CAGR=cagr, VOL=vol, SR=sr, SOR=pnl.mean() * 252 / (dn + 1e-12), MDD=mdd,
                CAL=cagr / (mdd + 1e-12), CVAR=cvar, TO=to, EXP=np.mean(used))


def sharpe_pvalue(a, b, B=1000, L=20, seed=SEED):
    """Circular block bootstrap, H0: SR(a) <= SR(b); one-sided p-value."""
    rng = np.random.default_rng(seed); n = len(a); d = []
    sr = lambda x: x.mean() / (x.std() + 1e-12)
    for _ in range(B):
        st = rng.integers(0, n, int(np.ceil(n / L)))
        ix = (st[:, None] + np.arange(L)).ravel()[:n] % n
        d.append(sr(a[ix]) - sr(b[ix]))
    return float(np.mean(np.array(d) <= 0))


def ece(p, y, bins=10):
    e, edges = 0.0, np.linspace(0, 1, bins + 1)
    for lo, hi in zip(edges[:-1], edges[1:]):
        m = (p >= lo) & (p < hi)
        if m.any():
            e += m.mean() * abs(p[m].mean() - y[m].mean())
    return e


def kupiec(viol, alpha=0.05):
    n, x = len(viol), int(viol.sum()); ph = max(min(x / n, 1 - 1e-9), 1e-9)
    lr = -2 * ((n - x) * np.log(1 - alpha) + x * np.log(alpha) - (n - x) * np.log(1 - ph) - x * np.log(ph))
    return x / n, 1 - chi2.cdf(lr, 1)


def card(row, w):
    a = {c: row["a_" + c] for c in FEATS}
    top = sorted(a, key=lambda c: -abs(a[c]))[:3]
    act = "FULL EXPOSURE" if w > 0.95 else f"REDUCED EXPOSURE ({w:.0%})"
    why = []
    if row["p_cal"] < 0.5 - GATE and row["agree"] >= AGREE_MIN: why.append("confident bearish forecast with agreeing rationales")
    if row["p_cal"] < 0.5 - GATE and row["agree"] < AGREE_MIN: why.append("bearish forecast ignored: GBM/MLP rationales disagree")
    if row["var95"] < VAR_LIMIT: why.append(f"VaR95 {row['var95']:.2%} breaches {VAR_LIMIT:.1%} limit")
    if row["ewma_vol"] > TARGET_VOL: why.append(f"vol {row['ewma_vol']:.0%} above {TARGET_VOL:.0%} budget")
    drv = ", ".join(f"{c} ({a[c]:+.3f})" for c in top)
    return (f"{act}. P(up)={row['p_cal']:.2f}; VaR95={row['var95']:.2%}; agreement={row['agree']:.2f}. "
            f"Drivers: {drv}. Risk notes: {'; '.join(why) if why else 'none'}.")


# ----------------------------------------------------------------------------- figures
def fig_architecture():
    import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(10, 3.4)); ax.axis("off")
    boxes = [("Perception\nAgent", "market data,\n13 features"), ("Forecast\nAgent", "LR + GBM + MLP\nisotonic calibration"),
             ("Risk\nAgent", "quantile VaR95,\nEWMA vol, DD"), ("Explanation\nAgent", "occlusion attributions,\nGBM-MLP agreement"),
             ("Governor\nAgent", "gates + sizing\n-> exposure w_t")]
    for i, (t, s) in enumerate(boxes):
        x = 0.02 + i * 0.197
        ax.add_patch(plt.Rectangle((x, 0.42), 0.165, 0.42, fc="#e8eef7", ec="#1f3b63", lw=1.4))
        ax.text(x + 0.0825, 0.70, t, ha="center", va="center", fontsize=10, weight="bold", family="serif")
        ax.text(x + 0.0825, 0.52, s, ha="center", va="center", fontsize=7.5, family="serif")
        if i < 4:
            ax.annotate("", xy=(x + 0.197, 0.63), xytext=(x + 0.165, 0.63), arrowprops=dict(arrowstyle="->", lw=1.4))
    ax.add_patch(plt.Rectangle((0.22, 0.05), 0.56, 0.2, fc="#fdf3e1", ec="#8a5a00", lw=1.2))
    ax.text(0.5, 0.15, "Decision card (audit log): action, P(up), VaR95, top drivers, triggered risk rules",
            ha="center", va="center", fontsize=8.5, family="serif")
    ax.annotate("", xy=(0.78, 0.25), xytext=(0.89, 0.42), arrowprops=dict(arrowstyle="->", lw=1.2))
    ax.annotate("", xy=(0.10, 0.42), xytext=(0.22, 0.15), arrowprops=dict(arrowstyle="->", lw=1.0, ls="--"))
    ax.text(0.005, 0.20, "feedback:\nrealised P&L, DD", fontsize=7, family="serif")
    fig.savefig(os.path.join(FIG, "fig1_architecture.png"), dpi=300, bbox_inches="tight"); plt.close(fig)


def make_figs(FD):
    import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
    plt.rcParams.update({"font.family": "serif", "font.size": 9})
    fig, ax = plt.subplots(2, 2, figsize=(10, 6), sharex="col")
    for j, key in enumerate(MARKETS):
        f = FD[key]; ix = pd.to_datetime(f["dates"])
        ax[0, j].plot(ix, f["bh"], label="Buy-and-hold", lw=1); ax[0, j].plot(ix, f["ens"], label="Ensemble signal", lw=1)
        ax[0, j].plot(ix, f["rax"], label="RA-XAgent", lw=1.4); ax[0, j].set_yscale("log")
        ax[0, j].set_title(MARKETS[key]["name"]); ax[0, j].legend(fontsize=7); ax[0, j].set_ylabel("Growth of 1 (log)")
        ax[1, j].plot(ix, f["ddbh"], lw=1, label="Buy-and-hold"); ax[1, j].plot(ix, f["ddrax"], lw=1, label="RA-XAgent")
        ax[1, j].set_ylabel("Drawdown (monthly trough)"); ax[1, j].legend(fontsize=7)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig2_equity_drawdown.png"), dpi=300); plt.close(fig)
    fig, ax = plt.subplots(1, 2, figsize=(10, 3.6))
    for j, key in enumerate(MARKETS):
        n, v = FD[key]["imp_names"][::-1], FD[key]["imp"][::-1]
        ax[j].barh(n, v, color="#1f3b63"); ax[j].set_title(MARKETS[key]["name"]); ax[j].set_xlabel("Mean |attribution| (probability units)")
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig3_importance.png"), dpi=300); plt.close(fig)
    fig, ax = plt.subplots(1, 2, figsize=(9, 3.6))
    for j, key in enumerate(MARKETS):
        (pe, ye), (pc, yc) = [[np.array([np.nan if v is None else v for v in a]) for a in pair] for pair in FD[key]["rel"]]
        ax[j].plot([0, 1], [0, 1], "k:", lw=0.8); ax[j].plot(pe, ye, "o-", ms=3, label="Ensemble (raw)")
        ax[j].plot(pc, yc, "s-", ms=3, label="Ensemble (isotonic)"); ax[j].set_xlim(0.3, 0.7); ax[j].set_ylim(0.3, 0.7)
        ax[j].set_title(MARKETS[key]["name"]); ax[j].set_xlabel("Predicted P(up)"); ax[j].set_ylabel("Observed frequency"); ax[j].legend(fontsize=7)
    fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig4_reliability.png"), dpi=300); plt.close(fig)


# ----------------------------------------------------------------------------- main
def run(synthetic):
    try:
        fig_architecture()
    except ImportError:
        pass
    curves, imps, rel = {}, {}, {}
    for key, m in MARKETS.items():
        df = load_synthetic(key) if synthetic else load_real(key, m)
        f, vix_src = features(df)
        tall, impw_all = walk_forward(f)
        tall = tall.join(f[["ewma_vol", "y_ret", "y", "ma_50_200", "vix"]])
        v = tall[tall.index < TEST_START]
        scores = []
        for tv, g in GRID:
            pnl, _ = backtest(governor(v, tv=tv, g=g), v["y_ret"].values, m["cost"], dd_breaker=True)
            scores.append(pnl.mean() / (pnl.std() + 1e-12) * np.sqrt(252))
        tv_sel, g_sel = GRID[int(np.argmax(scores))]
        put(f"{key}_SEL_TV", tv_sel, "{:.0%}"); put(f"{key}_SEL_G", g_sel, "{:.2f}"); put(f"{key}_VAL_SR", max(scores), "{:.2f}")
        put(f"{key}_NVAL", len(v), "{:d}")
        globals()["TARGET_VOL"], globals()["GATE"] = tv_sel, g_sel
        t = tall[(tall.index >= TEST_START) & (tall.index < TEST_END)].copy()
        h = tall[tall.index >= HOLD_START].copy(); hr = h["y_ret"].values
        hs = {"BH": backtest(np.ones(len(h)), hr, m["cost"]),
              "VT": backtest(np.minimum(1.0, TARGET_VOL / h["ewma_vol"].values), hr, m["cost"]),
              "RAX": backtest(governor(h), hr, m["cost"], dd_breaker=True),
              "NOXAI": backtest(governor(h, xai=False), hr, m["cost"], dd_breaker=True)}
        put(f"{key}_H_N", len(h), "{:d}"); put(f"{key}_H_END", f"{f.index[-1]:%d %b %Y}")
        for s_, (pnl, used) in hs.items():
            pf = perf(pnl, used)
            put(f"{key}_H_{s_}_RET", np.prod(1 + pnl) - 1, "{:.2%}"); put(f"{key}_H_{s_}_VOL", pf["VOL"], "{:.2%}")
            put(f"{key}_H_{s_}_SR", pf["SR"], "{:.2f}"); put(f"{key}_H_{s_}_MDD", pf["MDD"], "{:.2%}")
            put(f"{key}_H_{s_}_CVAR", pf["CVAR"], "{:.2%}")
        hv, hp = kupiec(hr < h["var95"].values)
        put(f"{key}_H_VIOL", hv, "{:.2%}"); put(f"{key}_H_KUPIEC", hp)
        nwin_val = int(np.ceil(len(v) / RETRAIN)); impw = impw_all[nwin_val:nwin_val + int(np.ceil(len(t) / RETRAIN))]
        ret, y = t["y_ret"].values, t["y"].values
        put(f"{key}_NOBS", len(f), "{:d}"); put(f"{key}_NTEST", len(t), "{:d}")
        put(f"{key}_UP", y.mean() * 100, "{:.1f}%"); put(f"{key}_VIXSRC", vix_src)
        put(f"{key}_PERIOD", f"{f.index[0]:%d %b %Y} - {f.index[-1]:%d %b %Y}")
        # predictive table
        for k, col in [("LR", "p_LR"), ("GBM", "p_GBM"), ("MLP", "p_MLP"), ("ENS", "p_ens"), ("ENSCAL", "p_cal")]:
            p = t[col].values
            put(f"{key}_P_{k}_ACC", accuracy_score(y, p > 0.5)); put(f"{key}_P_{k}_AUC", roc_auc_score(y, p))
            put(f"{key}_P_{k}_F1", f1_score(y, p > 0.5)); put(f"{key}_P_{k}_BRIER", brier_score_loss(y, p))
            put(f"{key}_P_{k}_ECE", ece(p, y))
        # strategies
        bh = backtest(np.ones(len(t)), ret, m["cost"])
        strat = {"BH": bh, "SMA": backtest((t["ma_50_200"] > 0).astype(float), ret, m["cost"]),
                 "LR": backtest((t["p_LR"] > 0.5).astype(float), ret, m["cost"]),
                 "GBM": backtest((t["p_GBM"] > 0.5).astype(float), ret, m["cost"]),
                 "MLP": backtest((t["p_MLP"] > 0.5).astype(float), ret, m["cost"]),
                 "ENS": backtest((t["p_ens"] > 0.5).astype(float), ret, m["cost"]),
                 "VT": backtest(np.minimum(1.0, TARGET_VOL / t["ewma_vol"].values), ret, m["cost"]),
                 "RAX": backtest(governor(t), ret, m["cost"], dd_breaker=True)}
        abl = {"RAX": strat["RAX"],
               "NORISK": backtest(governor(t, risk=False), ret, m["cost"], dd_breaker=False),
               "NOXAI": backtest(governor(t, xai=False), ret, m["cost"], dd_breaker=True),
               "NOGATE": backtest(governor(t, gate=False), ret, m["cost"], dd_breaker=True),
               "NOCAL": backtest(governor(t, cal=False), ret, m["cost"], dd_breaker=True)}
        for s, (pnl, used) in strat.items():
            for k, v in perf(pnl, used).items():
                fmt = "{:.2%}" if k in ("CAGR", "VOL", "MDD", "CVAR", "EXP") else "{:.2f}"
                put(f"{key}_T_{s}_{k}", v, fmt)
            put(f"{key}_T_{s}_PSR", "-" if s == "BH" else sharpe_pvalue(pnl, bh[0]), "{:.3f}")
        put(f"{key}_T_RAX_PVT", sharpe_pvalue(strat["RAX"][0], strat["VT"][0]))
        for s, (pnl, used) in abl.items():
            put(f"{key}_A_{s}_P", "-" if s == "RAX" else sharpe_pvalue(abl["RAX"][0], pnl), "{:.3f}")
            pf = perf(pnl, used)
            for k in ("CAGR", "SR", "MDD", "CVAR"):
                put(f"{key}_A_{s}_{k}", pf[k], "{:.2f}" if k == "SR" else "{:.2%}")
        # explanation & risk reliability
        rho = [spearmanr(impw[i], impw[i + 1])[0] for i in range(len(impw) - 1)]
        put(f"{key}_X_DTOP", t["dtop"].mean(), "{:.4f}"); put(f"{key}_X_DRND", t["drnd"].mean(), "{:.4f}")
        put(f"{key}_X_FRATIO", t["dtop"].mean() / (t["drnd"].mean() + 1e-12), "{:.2f}")
        put(f"{key}_X_STAB", np.nanmean(rho)); put(f"{key}_X_AGREE", t["agree"].mean())
        put(f"{key}_X_XGATE", (t["agree"] < AGREE_MIN).mean(), "{:.1%}")
        bear = t["p_cal"] < 0.5 - GATE
        put(f"{key}_X_BEAR", bear.mean(), "{:.1%}"); put(f"{key}_X_BEARVETO", (bear & (t["agree"] < AGREE_MIN)).mean(), "{:.1%}")
        for tv, g in GRID:
            pf = perf(*backtest(governor(t, tv=tv, g=g), ret, m["cost"], dd_breaker=True))
            put(f"{key}_SENS_{int(tv*100)}_{int(g*100)}", f"{pf['SR']:.2f} / {pf['MDD']:.1%}")
        for vl in (-0.020, -0.025, -0.030):
            pf = perf(*backtest(governor(t, vl=vl), ret, m["cost"], dd_breaker=True))
            put(f"{key}_SENSV_{int(-vl*1000)}", f"{pf['SR']:.2f} / {pf['MDD']:.1%}")
        for dl in (0.10, 0.15, 0.20):
            globals()["DD_LIMIT"] = dl
            pf = perf(*backtest(governor(t), ret, m["cost"], dd_breaker=True))
            put(f"{key}_SENSD_{int(dl*100)}", f"{pf['SR']:.2f} / {pf['MDD']:.1%}")
        globals()["DD_LIMIT"] = 0.15
        vr0, pk0 = kupiec(ret < t["var95_raw"].values)
        put(f"{key}_X_VIOLRAW", vr0, "{:.2%}"); put(f"{key}_X_KUPIECRAW", pk0)
        vr, pk = kupiec(ret < t["var95"].values)
        put(f"{key}_X_VIOL", vr, "{:.2%}"); put(f"{key}_X_KUPIEC", pk)
        put(f"{key}_X_VETO", (t["var95"] < VAR_LIMIT).mean(), "{:.1%}")
        raw = governor(t); used = strat["RAX"][1]
        put(f"{key}_X_DDON", np.mean(used < raw - 1e-9), "{:.1%}")
        # stress periods
        hv = t["vix"] >= t["vix"].quantile(2 / 3); lv = t["vix"] <= t["vix"].quantile(1 / 3)
        masks = {"COVID": (t.index >= STRESS["COVID"][0]) & (t.index <= STRESS["COVID"][1]),
                 "Y2022": (t.index >= STRESS["Y2022"][0]) & (t.index <= STRESS["Y2022"][1]),
                 "HV": hv.values, "LV": lv.values}
        for pn, mk in masks.items():
            for s in ("BH", "RAX"):
                x = strat[s][0][mk]
                if len(x) == 0:
                    put(f"{key}_S_{pn}_{s}_RET", "n/a"); put(f"{key}_S_{pn}_{s}_MDD", "n/a"); continue
                e = np.cumprod(1 + x)
                ann = pn in ("HV", "LV")
                put(f"{key}_S_{pn}_{s}_RET", (x.mean() * 252) if ann else e[-1] - 1, "{:.2%}")
                put(f"{key}_S_{pn}_{s}_MDD", (1 - e / np.maximum.accumulate(e)).max(), "{:.2%}")
        # global importance + decision cards
        gi = pd.Series(np.abs(t[["a_" + c for c in FEATS]]).mean().values, index=FEATS).sort_values(ascending=False)
        imps[key] = gi; put(f"{key}_TOP3", ", ".join(gi.index[:3]))
        t["w"] = used
        cand = [t["var95"].idxmin(), (t["w"] - 1).abs().idxmin()]
        for i, d in enumerate(cand, 1):
            put(f"{key}_CARD_{i}_DATE", f"{d:%d %b %Y}"); put(f"{key}_CARD_{i}", card(t.loc[d], t.loc[d, "w"]))
        curves[key] = (t.index, np.cumprod(1 + strat["BH"][0]), np.cumprod(1 + strat["RAX"][0]),
                       np.cumprod(1 + strat["ENS"][0]))
        bins = np.linspace(0, 1, 11); pc = t["p_cal"].values; pe = t["p_ens"].values
        rel[key] = [(np.array([p[(p >= a) & (p < b)].mean() if ((p >= a) & (p < b)).any() else np.nan for a, b in zip(bins[:-1], bins[1:])]),
                     np.array([y[(p >= a) & (p < b)].mean() if ((p >= a) & (p < b)).any() else np.nan for a, b in zip(bins[:-1], bins[1:])]))
                    for p in (pe, pc)]
        t.to_csv(os.path.join(RES, f"{key}_daily.csv"))
        print(f"[{m['name']}] Sharpe BH={R[key+'_T_BH_SR']} RAX={R[key+'_T_RAX_SR']} | MDD BH={R[key+'_T_BH_MDD']} RAX={R[key+'_T_RAX_MDD']}")
    FD = {}
    for key in MARKETS:
        ix, bh, rax, ens = curves[key]
        d = pd.DataFrame({"bh": bh, "rax": rax, "ens": ens}, index=ix)
        dd = pd.DataFrame({"ddbh": -(1 - bh / np.maximum.accumulate(bh)), "ddrax": -(1 - rax / np.maximum.accumulate(rax))}, index=ix)
        m = d.resample("ME").last().join(dd.resample("ME").min())
        FD[key] = {"dates": [f"{x:%Y-%m}" for x in m.index], **{c: [round(float(v), 4) for v in m[c]] for c in m.columns},
                   "imp_names": list(imps[key].index), "imp": [round(float(v), 5) for v in imps[key].values],
                   "rel": [[[None if np.isnan(v) else round(float(v), 4) for v in arr] for arr in pair] for pair in rel[key]]}
    with open(os.path.join(RES, "figdata.json"), "w") as fh:
        json.dump(FD, fh)
    try:
        make_figs(FD)
    except ImportError:
        pass
    R["_SYNTHETIC"] = bool(synthetic)
    with open(os.path.join(RES, "results.json"), "w") as fh:
        json.dump(R, fh, indent=1)
    print("Saved results/results.json and figures/. Next: python build_paper.py")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--synthetic", action="store_true")
    run(ap.parse_args().synthetic)
