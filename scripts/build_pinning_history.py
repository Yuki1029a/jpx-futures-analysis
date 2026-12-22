"""満期済み SQ と米国 0DTE のピンニング検証データを data/pinning/ に作る（ページ pages/4_Pinning.py が読む）。

使い方: python scripts/build_pinning_history.py [--us-src <0DTE スナップショット CSV のフォルダ>]
出力
  sq_events.csv : 満期ごとの K*・集中度・滞留比・SQ 値（月次は 2016-12 以降、ミニ週次は 2025-10 以降）
  sq_daily.csv  : 満期ごとの最終 11 営業日の日経平均・IV・最大建玉の行使価格
  us0dte_YYYYMMDD.csv, us_path.csv : --us-src を渡したときだけ更新
SQ 値: data/sq_monthly_history.json（公式）。無い月は日報（siop_dyr）の権利行使数量から範囲を求める。
      行使されたコールの最大の行使価格と、行使されず消滅したプットの最大の行使価格が下限、
      行使されたプットの最小の行使価格と、行使されず消滅したコールの最小の行使価格が上限になる。
"""
from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import numpy as np
import pandas as pd

import config
from data import pin_history as ph
from data import weekly_options as wk

JQ = config.CACHE_DIR / "jquants" / "op225"
REPORT = config.CACHE_DIR / "daily_report"
OI_XLSX = config.CACHE_DIR / "daily_oi"


def sq_bracket(sq_day: str, cm: str) -> tuple[float, float]:
    """日報の権利行使数量から SQ 値の (下限, 上限)。読めなければ (NaN, NaN)。"""
    f = REPORT / f"Daily_Report_OSE_{sq_day}.zip"
    if not f.exists():
        return np.nan, np.nan
    import fitz
    z = zipfile.ZipFile(f)
    doc = fitz.open(stream=z.read(f"siop_dyr_{sq_day}.pdf"), filetype="pdf")
    lo, hi = [], []
    num = lambda s: int(s.replace(",", "")) if re.fullmatch(r"[\d,]+", s) else 0
    for pg in doc:
        t = pg.get_text()
        if "日経225オプション" not in t:
            continue
        L = [x.strip() for x in t.split("\n")]
        for i, x in enumerate(L):
            if x == f"20{cm}" and i + 2 < len(L):  # 限月, 最終取引日, 未行使で消滅, …, 行使数量, 銘柄コード, 行使価格
                b = L[i + 1:i + 22]
                j = next((k for k, v in enumerate(b) if re.fullmatch(r"\d{7}18", v)), None)  # 末尾 18 = 日経225（TOPIX 等を除く）
                if j is None or j < 2 or j + 1 >= len(b) or not num(b[j + 1]):
                    continue
                K, ex, lapsed = num(b[j + 1]), num(b[j - 1]), num(b[1])
                if b[j][:2] in ("14", "19"):  # 銘柄コードの先頭 2 桁: コール 14/19、プット 13/18
                    (lo if ex else hi if lapsed else []).append(K)
                elif b[j][:2] in ("13", "18"):
                    (hi if ex else lo if lapsed else []).append(K)
    return (float(max(lo)), float(min(hi))) if lo and hi and max(lo) < min(hi) else (np.nan, np.nan)


def load_all() -> tuple[pd.DataFrame, dict]:
    """日ごとの (日経平均, ATM IV, 期近限月) と、期近の行使価格別建玉。"""
    rows, books = [], {}
    for f in sorted(JQ.glob("*.parquet")):
        d = f.stem
        x = pd.read_parquet(f, columns=["cm", "option_type", "strike", "oi", "iv", "underpx", "sqd"])
        x["sqd"] = pd.to_datetime(x.sqd)
        x = x[x.sqd > pd.Timestamp(d)]
        if x.empty:
            continue
        s = x.sqd.min()
        cm = x[x.sqd == s].cm.iloc[0]
        b, u, iv = ph.front_book(x, cm)
        rows.append((d, cm, s.strftime("%Y%m%d"), u, iv))
        books[d] = b
    return pd.DataFrame(rows, columns=["d", "cm", "sqd", "u", "iv"]), books


def one(kind: str, id_: str, label_cm: str, sqd: str, days: pd.DataFrame, book_of) -> tuple[dict | None, list[dict]]:
    n = ph.N_DAYS[kind]
    g = days.tail(max(n + 1, 11)).reset_index(drop=True)
    if len(g) < n + 1:
        return None, []
    a = len(g) - 1 - n
    b = book_of(g.d[a])
    if b is None or b.empty:
        return None, []
    s0, sig = float(g.u[a]), float(g.iv[a])
    K, oi, conc = ph.top_strike(b, s0)
    if not np.isfinite(K):
        return None, []
    c = g.u[a + 1:].to_numpy(float)
    ev = dict(kind=kind, id=id_, cm=label_cm, sqd=sqd, base=g.d[a], last=g.d.iloc[-1], s0=s0, iv=sig, K=K, oi=oi, conc=conc,
              last_close=c[-1], mean_abs=float(np.abs(c - K).mean()), max_abs=float(np.abs(c - K).max()),
              ratio=ph.stay_ratio(s0, c, K, sig))
    daily = []
    for r in g.itertuples():
        bb = book_of(r.d)
        k, o, cc = ph.top_strike(bb, r.u) if bb is not None and not bb.empty else (np.nan,) * 3
        at = float(bb.sum(axis=1).get(K, np.nan)) if bb is not None else np.nan
        daily.append(dict(id=id_, date=r.d, u=r.u, iv=r.iv, top=k, top_oi=o, top_conc=cc, K_oi=at))
    return ev, daily


def build_sq() -> None:
    days, books = load_all()
    today = days.d.max()
    hist = json.loads((config.PROJECT_ROOT / "data" / "sq_monthly_history.json").read_text(encoding="utf-8"))
    ev, dl = [], []
    for cm, g in days.groupby("cm"):
        sqd = g.sqd.iloc[0]
        if sqd > today:
            continue
        e, d = one("monthly", cm, cm, sqd, g.sort_values("d"), books.get)
        if e is None:
            continue
        q = hist.get(f"20{cm[:2]}-{cm[2:]}")
        lo, hi = (np.nan, np.nan) if q else sq_bracket(sqd, cm)
        e.update(sq=q if q else np.nan, sq_lo=lo, sq_hi=hi)
        ev.append(e)
        dl += d
    # ミニ週次: ID は最終取引日 YYMMDD。建玉は建玉残高表、日経平均と IV（期近月次の ATM）は J-Quants
    mini: dict[str, dict[str, pd.DataFrame]] = {}
    for f in sorted(OI_XLSX.glob("*open_interest.xlsx")):
        d = f.name[:8]
        for r in wk.load_mini_oi(datetime.strptime(d, "%Y%m%d").date()):
            mini.setdefault(r.contract_month, {}).setdefault(d, []).append((float(r.strike_price), r.option_type, float(r.current_oi)))
    alld = days.sort_values("d")
    for code, h in sorted(mini.items()):
        last = "20" + code
        g = alld[alld.d <= last]
        if g.empty or g.d.iloc[-1] != last:
            continue
        fr = {d: pd.DataFrame(v, columns=["strike", "t", "oi"]).pivot_table(index="strike", columns="t", values="oi", aggfunc="sum").fillna(0) for d, v in h.items()}
        g = g[g.d.isin(fr)]
        nxt = alld[alld.d > last].d
        e, d = one("weekly", code, code, nxt.iloc[0] if len(nxt) else "", g, fr.get)
        if e is None or e["oi"] < 100:
            continue
        # 建玉が途中の日で欠けると「n 営業日前」がずれるため、連続していない満期は外す
        idx = alld.d.tolist()
        if idx.index(e["last"]) - idx.index(e["base"]) != ph.N_DAYS["weekly"]:
            continue
        e.update(sq=np.nan, sq_lo=np.nan, sq_hi=np.nan)
        ev.append(e)
        dl += d
    ph.DIR.mkdir(exist_ok=True)
    E = pd.DataFrame(ev).round(6)
    E.to_csv(ph.DIR / "sq_events.csv", index=False)
    pd.DataFrame(dl).round(6).to_csv(ph.DIR / "sq_daily.csv", index=False)
    print(E.groupby("kind").size().to_dict())


def build_us(src: Path) -> None:
    """yfinance で保存した SPX 当日満期のチェーンを、SPXW（引け決済）・現値 ±4% に絞って保存する。"""
    import yfinance as yf
    by: dict[str, list[pd.DataFrame]] = {}
    for f in sorted(src.glob("spx0dte_*ET.csv")):
        _, day, hm = f.stem.split("_")
        d = pd.read_csv(f)
        d = d[d.contractSymbol.str.startswith("SPXW")].copy()
        lt = pd.to_datetime(d.lastTradeDate, utc=True).dt.tz_convert("America/New_York").dt.strftime("%Y%m%d")
        d["volume"] = d.volume.where(lt == day).fillna(0)  # 前日以前の出来高が残っている行を除く
        d = d[(d.strike - d.spot).abs() < d.spot * 0.04]
        d["mid"] = ((d.bid + d.ask) / 2).where((d.bid > 0) & (d.ask > 0))
        by.setdefault(day, []).append(d.assign(t=hm[:4], oi=d.openInterest.fillna(0))[["t", "spot", "strike", "cp", "oi", "volume", "mid"]])
    for day, v in by.items():
        pd.concat(v).to_csv(ph.DIR / f"us0dte_{day}.csv", index=False)
    old = ph.DIR / "us_path.csv"
    P = [pd.read_csv(old, parse_dates=["time"])] if old.exists() else []
    for iv, per in (("1m", "7d"),):
        h = yf.Ticker("^SPX").history(period=per, interval=iv).Close
        h.index = h.index.tz_convert("America/New_York").tz_localize(None)
        h = h[h.index.strftime("%Y%m%d").isin(list(by))]
        P.append(pd.DataFrame({"time": h.index, "price": h.values.round(2)}))
    pd.concat(P).drop_duplicates("time", keep="last").sort_values("time").to_csv(old, index=False)
    c = yf.Ticker("^GSPC").history(start="2012-01-01", interval="1d", auto_adjust=False).Close
    c.index = c.index.tz_localize(None)
    rows = []
    for lab, x in (("2022/5/11 以降（毎営業日が満期）", c["2022-05-11":]), ("2012〜2015年（毎日満期の導入前）", c["2012":"2015"])):
        for step in (5, 25, 50, 100):
            r = (x / step) % 1
            k = float((np.minimum(r, 1 - r) < 0.1).mean())
            rows.append((lab, step, len(x), k, (k - 0.2) / np.sqrt(0.2 * 0.8 / len(x))))
    pd.DataFrame(rows, columns=["period", "step", "n", "near", "z"]).round(4).to_csv(ph.DIR / "us_close_test.csv", index=False)
    print("US", {k: len(v) for k, v in by.items()}, "path", sum(map(len, P)))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--us-src", type=Path)
    a = ap.parse_args()
    build_sq()
    if a.us_src:
        build_us(a.us_src)
