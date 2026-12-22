"""満期済み SQ・米国当日満期（0DTE）のピンニング検証に使う指標と読み込み。

定義（満期ごと）
  基準日 b   : 最終取引日の n 営業日前（月次 n=5、ミニ週次 n=3）。以後の n 日の終値 S_1..S_n を評価する
  最大建玉の行使価格 K* : 基準日の時点で、日経平均の ±3% 以内にある行使価格のうち建玉（C＋P）が最大のもの（後知恵を避けるため基準日で固定）
  集中度     : K* の建玉 ÷ 日経平均 ±12% 以内の全行使価格の建玉
  滞留比     : (1/n)Σ|ln(S_t/K*)| ÷ その期待値。期待値は基準日の終値と ATM の IV から出した対数正規（ドリフトなし）の値。
               1 未満なら、IV が示す値動きより K* の近くにとどまったことを示す
集計は scripts/build_pinning_history.py が data/pinning/ に保存する。
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.special import ndtr

DIR = Path(__file__).resolve().parent / "pinning"
NEAR, WIDE = 0.03, 0.12
N_DAYS = {"monthly": 5, "weekly": 3}
YEAR = 250.0


def front_book(df: pd.DataFrame, cm: str) -> tuple[pd.DataFrame, float, float]:
    """J-Quants の 1 日分から、限月 cm の行使価格別建玉（列 CALL, PUT）、日経平均、ATM の IV（小数）。"""
    g = df[df.cm == cm]
    u = float(g.underpx.iloc[0])
    p = g.pivot_table(index="strike", columns="option_type", values="oi", aggfunc="sum").fillna(0).astype(float)
    p.index = p.index.astype(float)
    p = p.reindex(columns=["CALL", "PUT"], fill_value=0.0)
    iv = g.assign(a=(g.strike.astype(float) - u).abs()).sort_values("a").iv.iloc[:2].mean() / 100
    return p[(p.index > u * (1 - WIDE)) & (p.index < u * (1 + WIDE))], u, float(iv)


def top_strike(book: pd.DataFrame, u: float) -> tuple[float, float, float]:
    """(K*, 建玉, 集中度)。該当が無ければ NaN。"""
    t = book.sum(axis=1)
    n = t[(t.index > u * (1 - NEAR)) & (t.index < u * (1 + NEAR))]
    if n.empty or n.max() <= 0:
        return np.nan, np.nan, np.nan
    return float(n.idxmax()), float(n.max()), float(n.max() / t.sum())


def expected_abs(m: float, s: np.ndarray) -> np.ndarray:
    """E|N(m, s²)|。"""
    return s * np.sqrt(2 / np.pi) * np.exp(-m * m / (2 * s * s)) + m * (1 - 2 * ndtr(-m / s))


def stay_ratio(s0: float, closes, K: float, sig: float) -> float:
    """滞留比。closes は基準日の翌営業日から最終取引日までの終値。"""
    c = np.asarray(closes, float)
    s = sig * np.sqrt(np.arange(1, len(c) + 1) / YEAR)
    return float(np.abs(np.log(c / K)).mean() / expected_abs(np.log(s0 / K), s).mean())


def load_events() -> pd.DataFrame:
    f = DIR / "sq_events.csv"
    return pd.read_csv(f, dtype={"id": str, "cm": str, "base": str, "last": str}) if f.exists() else pd.DataFrame()


def load_daily() -> pd.DataFrame:
    f = DIR / "sq_daily.csv"
    return pd.read_csv(f, dtype={"id": str, "date": str}) if f.exists() else pd.DataFrame()


def us_days() -> list[str]:
    return sorted((p.stem[-8:] for p in DIR.glob("us0dte_2*.csv")), reverse=True)


def load_us(day: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """(行使価格別スナップショット, 日中の指数)。時刻は米東部。"""
    snap = pd.read_csv(DIR / f"us0dte_{day}.csv", dtype={"t": str})
    path = pd.read_csv(DIR / "us_path.csv", parse_dates=["time"])
    return snap, path[path.time.dt.strftime("%Y%m%d") == day].reset_index(drop=True)


US_YEAR = 252.0
US_DELAY = 15  # Yahoo の気配・出来高の遅れ（分）。スナップショット時刻からこの分を引いた時刻の値とみなす


def us_minutes_left(hhmm: str) -> float:
    """スナップショットの中身（15 分遅れ）の時点から 16:00 ET までの分数。"""
    return 16 * 60 - (int(hhmm[:2]) * 60 + int(hhmm[2:]) - US_DELAY)


def us_state(snap: pd.DataFrame, hhmm: str) -> dict:
    """その時刻の ATM ストラドルから、先渡価格 F と、引けまでの 1σ（対数）を出す。気配が無ければ NaN。

    ATM ストラドル ≈ F·s·√(2/π)（s = 残り時間の 1σ）を s について解く。
    """
    d = snap[snap.t == hhmm]
    m = d.pivot_table(index="strike", columns="cp", values="mid").reindex(columns=["C", "P"]).dropna()
    if m.empty or us_minutes_left(hhmm) <= 0:
        return {"F": np.nan, "s": np.nan, "straddle": np.nan}
    K = float((m.C - m.P).abs().idxmin())
    F, sd = K + m.C[K] - m.P[K], m.C[K] + m.P[K]
    return {"F": float(F), "s": float(sd / F / np.sqrt(2 / np.pi)), "straddle": float(sd)}


def us_stay(path: pd.DataFrame, hhmm: str, K: float, s: float) -> dict | None:
    """hhmm の時点から引けまでの、K への滞留比と実現ボラ比（1 分足の実現 ÷ ストラドルの織り込み）。"""
    left = us_minutes_left(hhmm)
    p = path[path.time.dt.hour * 60 + path.time.dt.minute >= 16 * 60 - left].price.to_numpy(float)
    if len(p) < 10 or not np.isfinite(s):
        return None
    x = np.log(p)
    f = np.arange(1, len(p)) / (len(p) - 1)
    return {"ratio": float(np.abs(x[1:] - np.log(K)).mean() / expected_abs(x[0] - np.log(K), s * np.sqrt(f)).mean()),
            "rv_ratio": float(np.sqrt((np.diff(x) ** 2).sum()) / s), "max_abs": float(np.abs(p - K).max()),
            "lo": float(p.min()), "hi": float(p.max()), "close": float(p[-1])}
