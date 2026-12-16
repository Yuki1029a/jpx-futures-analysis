"""理論ボラ（JPX 基準ボラティリティ）と日経平均終値の日次系列。リアライズドボラは読み込み時に計算する。

保存先: R2 jquants/derived/vol_daily.csv、ローカル cache/derived/vol_daily.csv（列: date, basevol, underpx, cm）
更新: scripts/fetch_jquants_options.py が日次取得の最後に update() を呼ぶ。
  basevol … J-Quants の BaseVol（%）。JPX が理論価格の計算に使う基準ボラティリティで、ATM のプット IV とコール IV の平均
  underpx … J-Quants の UnderPx（日経平均の終値）
  cm      … basevol の元になった限月。全限月共通の値しか配信されないため、各限月の ATM IV と突き合わせて特定する
"""
from __future__ import annotations

import io
import logging
from datetime import date, timedelta

import numpy as np
import pandas as pd

import config
from data import jquants_options as jq
from data.r2_storage import r2_get, r2_put

logger = logging.getLogger(__name__)
R2_KEY = "jquants/derived/vol_daily.csv"
LOCAL = config.CACHE_DIR / "derived" / "vol_daily.csv"
COLS = ["date", "basevol", "underpx", "cm"]
ANNUAL = 250  # 年率換算の営業日数（scripts/ の既存レポートと同じ）
RV_WINDOWS = (5, 10, 20, 60)


def _base_cm(df: pd.DataFrame, bv: float, u: float) -> str:
    """basevol と ATM 付近のプット・コール平均 IV が一致する限月。見つからなければ空文字。"""
    x = df[(df.strike.astype(float) - u).abs() < 1000]
    for cm in sorted(x.cm.unique())[:3]:
        p = x[x.cm == cm].pivot_table(index="strike", columns="option_type", values="iv")
        if {"PUT", "CALL"} <= set(p.columns) and ((p.PUT + p.CALL) / 2 - bv).abs().min() < 1e-3:
            return cm
    return ""


def day_row(day: str, df: pd.DataFrame) -> dict | None:
    bv, u = df.basevol.dropna(), df.underpx.dropna()
    if bv.empty or u.empty:
        return None
    bv, u = float(bv.iloc[0]), float(u.iloc[0])
    return {"date": day, "basevol": bv, "underpx": u, "cm": _base_cm(df, bv, u)}


def _read(body: bytes | None) -> pd.DataFrame:
    if not body:
        return pd.DataFrame(columns=COLS)
    return pd.read_csv(io.BytesIO(body), dtype={"date": str, "cm": str}, keep_default_na=True).fillna({"cm": ""})[COLS]


def _load_base() -> pd.DataFrame:
    """R2 とローカルの保存済み系列を合わせたもの（同じ日は R2 を優先）。"""
    parts = [_read(LOCAL.read_bytes() if LOCAL.exists() else None), _read(r2_get(R2_KEY))]
    parts = [p for p in parts if not p.empty]
    if not parts:
        return pd.DataFrame(columns=COLS)
    return pd.concat(parts).drop_duplicates("date", keep="last").sort_values("date").reset_index(drop=True)


def _fill(base: pd.DataFrame, days: list[str]) -> pd.DataFrame:
    """base に無い日を J-Quants 日次ファイルから補う。"""
    have, rows = set(base.date), []
    for d in days:
        if d in have:
            continue
        df = jq.load_day(d)
        row = day_row(d, df) if df is not None and not df.empty else None
        if row:
            rows.append(row)
    if not rows:
        return base
    new = pd.DataFrame(rows)[COLS]
    return (new if base.empty else pd.concat([base, new])).sort_values("date").reset_index(drop=True)


def _recent_weekdays(n: int) -> list[str]:
    ds = [date.today() - timedelta(days=i) for i in range(n)]
    return [d.strftime("%Y%m%d") for d in ds if d.weekday() < 5]


def update(upload: bool = False) -> tuple[int, str]:
    """未収録の日を追記して保存し、(総日数, 最終日) を返す。ローカルの全日次ファイルと直近 14 暦日が対象。"""
    local_days = [p.stem for p in jq.LOCAL.glob("*.parquet")]
    s = _fill(_load_base(), sorted(set(local_days) | set(_recent_weekdays(14))))
    if s.empty:
        return 0, ""
    body = s.to_csv(index=False).encode("utf-8")
    LOCAL.parent.mkdir(parents=True, exist_ok=True)
    LOCAL.write_bytes(body)
    if upload and not r2_put(R2_KEY, body):
        logger.warning("vol_daily: R2 へ保存できませんでした")
    return len(s), s.date.iloc[-1]


def load() -> pd.DataFrame:
    """日次系列。index=日付、列 = basevol, underpx, cm, ret（前日比の対数収益率）, rv5, rv10, rv20, rv60（年率 %）。

    RV_n = √(250 × 直近 n 営業日の日次対数収益率の不偏分散)。要約ファイルの更新前でも、直近の日次ファイルがあれば補う。
    """
    s = _fill(_load_base(), _recent_weekdays(14))
    if s.empty:
        return s
    s = s.assign(dt=pd.to_datetime(s.date, format="%Y%m%d")).set_index("dt")
    s["ret"] = np.log(s.underpx.astype(float)).diff()
    for n in RV_WINDOWS:
        s[f"rv{n}"] = s.ret.rolling(n).std() * np.sqrt(ANNUAL) * 100
    return s
