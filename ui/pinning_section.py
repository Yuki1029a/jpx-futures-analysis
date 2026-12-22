"""満期ピンニングのページのタブ: 満期済み SQ の検証、米国 0DTE（SPXW）。指標の定義は data/pin_history.py。"""
from __future__ import annotations

from datetime import datetime

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

from data import jquants_options as jq
from data import pin_history as ph
from data import pinning as pn
from data import weekly_options as wk

C_CALL, C_PUT, C_LINE, C_MUTED, C_K = "#2a78d6", "#eb6834", "#4f8fdc", "#a3a29c", "#888780"
KIND = {"monthly": "月次（日経225オプション）", "weekly": "週次（日経225ミニオプション）"}
US_NEAR = 0.02


def _d(s: str) -> str:
    return f"{s[4:6].lstrip('0')}/{s[6:].lstrip('0')}"


@st.cache_data(ttl=600, show_spinner=False)
def _events() -> tuple[pd.DataFrame, pd.DataFrame]:
    return ph.load_events(), ph.load_daily()


@st.cache_data(show_spinner=False)
def _last_book(kind: str, id_: str, day: str, u: float) -> pd.DataFrame:
    """最終取引日の行使価格別建玉（列 CALL, PUT）。取得できなければ空。"""
    if kind == "monthly":
        df = jq.load_day(day)
        return ph.front_book(df, id_)[0] if df is not None and (df.cm == id_).any() else pd.DataFrame()
    r = [(float(x.strike_price), x.option_type, float(x.current_oi)) for x in wk.load_mini_oi(datetime.strptime(day, "%Y%m%d").date())
         if x.contract_month == id_]
    if not r:
        return pd.DataFrame()
    p = pd.DataFrame(r, columns=["k", "t", "oi"]).pivot_table(index="k", columns="t", values="oi", aggfunc="sum").fillna(0)
    return p.reindex(columns=["CALL", "PUT"], fill_value=0.0)


def _path_oi_fig(x, y, K, book, name, extra=None, xtype="category") -> go.Figure:
    """左: 価格の推移と K、右: 行使価格別の棒（縦軸を共有）。"""
    fig = make_subplots(rows=1, cols=2, shared_yaxes=True, column_widths=[0.68, 0.32], horizontal_spacing=0.02,
                        subplot_titles=(name, book.attrs.get("title", "建玉（枚）")))
    fig.add_trace(go.Scatter(x=x, y=y, mode="lines+markers" if xtype == "category" else "lines", name=name, showlegend=False,
                             line=dict(color=C_LINE, width=2), marker=dict(size=8), hovertemplate="%{x}<br>%{y:,.0f}<extra></extra>"), row=1, col=1)
    fig.add_hline(y=K, line=dict(color=C_K, width=1.5, dash="dash"), row=1, col="all")
    if extra is not None:
        fig.add_trace(extra, row=1, col=1)
    for col, lab, c in (("CALL", "コール", C_CALL), ("PUT", "プット", C_PUT)):
        fig.add_trace(go.Bar(y=book.index, x=book[col], orientation="h", name=lab, marker_color=c,
                             hovertemplate="%{y:,.0f}: %{x:,.0f}枚<extra>" + lab + "</extra>"), row=1, col=2)
    fig.update_layout(height=430, barmode="stack", bargap=0.15, margin=dict(l=10, r=10, t=60, b=10),
                      legend=dict(orientation="h", y=1.16, x=1, xanchor="right"))
    fig.update_yaxes(tickformat=",.0f")
    if xtype == "category":
        fig.update_xaxes(type="category", row=1, col=1)
    return fig


def _pos_fig(E: pd.DataFrame, e: pd.Series, label: str) -> go.Figure:
    o = E[E.id != e.id]
    fig = go.Figure(go.Scatter(x=o.conc * 100, y=o.ratio, mode="markers", marker=dict(size=8, color=C_MUTED, line=dict(color="white", width=1)),
                               text=o.label, hovertemplate="%{text}<br>集中度 %{x:.1f}%<br>滞留比 %{y:.2f}<extra></extra>", showlegend=False))
    fig.add_trace(go.Scatter(x=[e.conc * 100], y=[e.ratio], mode="markers+text", text=[label], textposition="middle left" if e.conc > E.conc.median() else "middle right",
                             marker=dict(size=13, color=C_CALL, line=dict(color="white", width=2)), showlegend=False,
                             hovertemplate="%{text}<br>集中度 %{x:.1f}%<br>滞留比 %{y:.2f}<extra></extra>"))
    fig.add_hline(y=1, line=dict(color=C_K, width=1, dash="dot"))
    fig.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=10))
    fig.update_xaxes(title="集中度（%、基準日の K* の建玉 ÷ ±12% 以内の全建玉）")
    fig.update_yaxes(title="滞留比（小さいほど K* の近くに滞留）", rangemode="tozero")
    return fig


def _summary(E: pd.DataFrame) -> pd.DataFrame:
    q1, q2 = E.conc.quantile([1 / 3, 2 / 3])
    rows = []
    for lab, g in (("全体", E), ("集中度 上位 1/3", E[E.conc >= q2]), ("集中度 下位 1/3", E[E.conc <= q1])):
        s = g[g.sq_mid.notna()]
        rows.append({"区分": lab, "満期数": len(g), "滞留比（中央値）": g.ratio.median(),
                     "最終日終値が K*±0.5%（%）": ((g.last_close / g.K - 1).abs() < 0.005).mean() * 100,
                     "SQ 値が K*±0.5%（%）": ((s.sq_mid / s.K - 1).abs() < 0.005).mean() * 100 if len(s) else np.nan,
                     "終値→SQ の動き（中央値 %）": (s.sq_mid / s.last_close - 1).abs().median() * 100 if len(s) else np.nan})
    return pd.DataFrame(rows)


def expired_tab(E_: float) -> None:
    ev, dl = _events()
    if ev.empty:
        st.info("data/pinning/sq_events.csv がありません。scripts/build_pinning_history.py を実行してください。")
        return
    ev = ev.copy()
    ev["sq_mid"] = ev.sq.fillna((ev.sq_lo + ev.sq_hi) / 2)
    ev["label"] = [f"20{i[:2]}年{int(i[2:])}月限" if k == "monthly" else f"{i[:2]}/{i[2:4]}/{i[4:]} 最終取引" for k, i in zip(ev.kind, ev.id)]
    c = st.columns([1, 1, 1])
    kind = c[0].radio("種類", list(KIND), format_func=KIND.get, horizontal=False)
    X = ev[ev.kind == kind].sort_values("last", ascending=False).reset_index(drop=True)
    n = ph.N_DAYS[kind]
    lab = dict(zip(X.id, X.label))
    id_ = c[1].selectbox("満期", list(X.id), format_func=lab.get)
    phi = c[2].slider("ヘッジ主体の買い持ち比率（建玉に対する割合）", -1.0, 1.0, 0.25, 0.05, key="pin_phi_exp",
                      help="K* の建玉のうち、デルタヘッジする主体が買い持ちしている割合という仮定。価格弾性はサイドバーの値を使う")
    e = X[X.id == id_].iloc[0]
    rank_r, rank_c = int((X.ratio < e.ratio).sum()) + 1, int((X.conc > e.conc).sum()) + 1

    m = st.columns(4)
    m[0].metric("K*（最大建玉）", f"{e.K:,.0f}", f"集中度 {e.conc * 100:.1f}%・{len(X)}中{rank_c}位", delta_color="off", delta_arrow="off")
    m[1].metric(f"終値と K* の差（{n}日平均）", f"{e.mean_abs:,.0f} 円", f"最大 {e.max_abs:,.0f} 円", delta_color="off", delta_arrow="off")
    m[2].metric("滞留比", f"{e.ratio:.2f}", f"小さい順に{len(X)}中{rank_r}位", delta_color="off", delta_arrow="off",
                help="K* からの距離の実績 ÷ IV が示す期待値。1 未満なら IV が示すより K* の近くに滞留")
    if pd.notna(e.sq):
        m[3].metric("SQ 値", f"{e.sq:,.2f}", f"K* との差 {e.sq - e.K:+,.0f} 円", delta_color="off", delta_arrow="off")
    elif pd.notna(e.sq_mid):
        m[3].metric("SQ 値（推定）", f"約{e.sq_mid:,.0f}", f"{e.sq_lo:,.0f}〜{e.sq_hi:,.0f}", delta_color="off", delta_arrow="off",
                    help="公式値が未収録のため、日報の権利行使数量（行使された行使価格の境目）から求めた範囲")
    else:
        m[3].metric("最終日終値と K* の差", f"{e.last_close - e.K:+,.0f} 円", "SQ 値は未収録", delta_color="off", delta_arrow="off")

    g = dl[dl.id == id_].reset_index(drop=True)
    x = [_d(s) for s in g.date]
    extra = None
    if pd.notna(e.sq_mid):
        extra = go.Scatter(x=[f"SQ {_d(str(int(e.sqd)))}"], y=[e.sq_mid], mode="markers", name="SQ 値",
                           marker=dict(symbol="diamond", size=13, color=C_PUT, line=dict(color="white", width=2)),
                           hovertemplate="SQ 値 %{y:,.0f}<extra></extra>")
    book = _last_book(kind, id_, e["last"], float(g.u.iloc[-1]))
    lo = min(g.u.min(), e.K, e.sq_mid if pd.notna(e.sq_mid) else np.inf) * 0.985
    hi = max(g.u.max(), e.K, e.sq_mid if pd.notna(e.sq_mid) else 0) * 1.015
    book = book[(book.index >= lo) & (book.index <= hi)] if len(book) else pd.DataFrame(columns=["CALL", "PUT"], dtype=float)
    book.attrs["title"] = f"{_d(e['last'])} の建玉（枚）"
    fig = _path_oi_fig(x, g.u, e.K, book, "日経平均の終値（破線は K*、ひし形は SQ 値）", extra)
    fig.update_yaxes(range=[lo, hi])
    st.plotly_chart(fig, use_container_width=True)

    mult = 1.0 if kind == "monthly" else 0.1  # ミニオプション 1 枚 = ラージ 0.1 枚分
    ps = {t: float(pn.pressure(e.K, [e.K], [phi * e.oi * mult], E_, float(g.iv.iloc[-1]), h / pn.YEAR)[0])
          for t, h in (("5営業日前", 5), ("1営業日前", 1), ("1時間前", 1 / 5.5))}
    st.caption(f"モデルが示す K* でのヘッジ圧力 p（比率 {phi:+.2f}、サイドバーの価格弾性）: "
               + "、".join(f"{k} {v:+.2f}（値動き {(1 / max(1 + v, pn.MIN_DENOM) - 1) * 100:+.0f}%）" for k, v in ps.items())
               + "。時間は最終取引の終わりから数えています。")

    st.subheader("ほかの満期との比較")
    st.plotly_chart(_pos_fig(X, e, e.label), use_container_width=True)
    S = _summary(X)
    st.dataframe(S.style.format({c_: "{:.2f}" if "滞留比" in c_ or "動き" in c_ else "{:.1f}" for c_ in S.columns[2:]}, na_rep="—"),
                 hide_index=True, use_container_width=True)
    rho = X[["conc", "ratio"]].corr("spearman").iloc[0, 1]
    st.caption(f"集中度と滞留比の順位相関は {rho:+.2f} です（{len(X)} 満期）。負が大きいほど、建玉が集中した満期で滞留が強いことを示します。"
               "日経平均の SQ 値は翌営業日の寄付で決まるため、最終日の終値までの滞留と SQ 値は別に集計しています。")
    with st.expander("日別の推移と、全満期の一覧"):
        t = pd.DataFrame({"日付": g.date.map(lambda s: f"{s[:4]}/{s[4:6]}/{s[6:]}"), "終値": g.u, "K* との差": g.u - e.K, "ATM の IV（%）": g.iv * 100,
                          "K* の建玉": g.K_oi, "その日の最大建玉の行使価格": g.top})
        st.dataframe(t.style.format({"終値": "{:,.0f}", "K* との差": "{:+,.0f}", "ATM の IV（%）": "{:.1f}", "K* の建玉": "{:,.0f}",
                                     "その日の最大建玉の行使価格": "{:,.0f}"}, na_rep="—"), hide_index=True, use_container_width=True)
        t = X[["label", "K", "oi", "conc", "mean_abs", "ratio", "last_close", "sq_mid"]].assign(conc=X.conc * 100)
        t.columns = ["満期", "K*", "K* の建玉", "集中度（%）", "終値と K* の差（平均）", "滞留比", "最終日終値", "SQ 値（範囲は中央）"]
        st.dataframe(t.style.format({"K*": "{:,.0f}", "K* の建玉": "{:,.0f}", "集中度（%）": "{:.1f}", "終値と K* の差（平均）": "{:,.0f}",
                                     "滞留比": "{:.2f}", "最終日終値": "{:,.0f}", "SQ 値（範囲は中央）": "{:,.0f}"}, na_rep="—"),
                     hide_index=True, use_container_width=True, height=360)
    st.markdown(f"""
- **基準日**: 最終取引日の {n} 営業日前（この満期は {_d(e.base)}）。**K***: 基準日の終値の ±3% 以内で建玉（C＋P）が最大の行使価格。結果を見て選ばないよう基準日で固定しています。
- **滞留比** = (1/{n})Σ|ln(S_t/K*)| ÷ その期待値。期待値は、基準日の終値と ATM の IV から出した対数正規（ドリフトなし）の値です{"" if kind == "monthly" else "（IV は期近月次の ATM）"}。
- 滞留はピンニングと矛盾しない動きを示すだけで、ヘッジ売買が原因だったことの証明にはなりません。
""")


def _book_at(snap: pd.DataFrame, t: str, col: str) -> pd.DataFrame:
    p = snap[snap.t == t].pivot_table(index="strike", columns="cp", values=col, aggfunc="sum").fillna(0.0)
    p = p.reindex(columns=["C", "P"], fill_value=0.0)
    p.columns = ["CALL", "PUT"]
    return p


def us_tab() -> None:
    days = ph.us_days()
    if not days:
        st.info("data/pinning/ に 0DTE の記録がありません。")
        return
    full = [d for d in days if ph.load_us(d)[0].t.nunique() > 1]
    c = st.columns([1, 1.6, 1])
    day = c[0].selectbox("満期日（米東部）", days, index=days.index(full[0]) if full else 0, format_func=lambda d: f"{d[:4]}/{d[4:6]}/{d[6:]}")
    snap, path = ph.load_us(day)
    ts = [t for t in sorted(snap.t.unique()) if t >= "0945" or snap.t.nunique() == 1]
    t = c[1].select_slider("記録した時刻（ET。中身は約 15 分前の値）", ts, value="1215" if "1215" in ts else ts[-1],
                           format_func=lambda v: f"{v[:2]}:{v[2:]}") if len(ts) > 1 else ts[0]
    s0 = float(path.price.iloc[0])
    oi, vol = _book_at(snap, ts[0], "oi"), _book_at(snap, t, "volume")
    near = oi.sum(axis=1)[lambda v: (v.index > s0 * (1 - US_NEAR)) & (v.index < s0 * (1 + US_NEAR))].sort_values(ascending=False)
    K = c[2].selectbox("対象の行使価格 K（前日建玉）", list(near.index[:8]), format_func=lambda k: f"{k:,.0f}（{near[k]:,.0f}枚）",
                       help="始値 ±2% 以内で、前日建玉（C＋P）の多い順。既定は最大の行使価格。範囲を ±3% に広げると選ばれる行使価格が変わる日がある")
    z = ph.us_state(snap, t)
    q = ph.us_stay(path, t, K, z["s"])
    left = ph.us_minutes_left(t)

    m = st.columns(4)
    close = float(path.price.iloc[-1])
    m[0].metric("SPX 終値", f"{close:,.2f}", f"K との差 {close - K:+,.1f}", delta_color="off", delta_arrow="off")
    if q and left > 0:
        m[1].metric("引けまでの 1σ（織り込み）", f"±{z['s'] * z['F']:,.1f} pt", f"残り {left:.0f} 分", delta_color="off", delta_arrow="off",
                    help="ATM ストラドル ÷ √(2/π)")
        m[2].metric("以降の K への滞留比", f"{q['ratio']:.2f}", f"値幅 {q['lo']:,.0f}〜{q['hi']:,.0f}", delta_color="off", delta_arrow="off")
        m[3].metric("実現ボラ ÷ 織り込み", f"{q['rv_ratio']:.2f}", help="1 分足の実現ボラ ÷ ストラドルが示すボラ。1 未満が通常で、それだけではピンの証拠にならない")

    kind = st.radio("右の棒", ["当日の出来高", "前日の建玉"], horizontal=True)
    bk = (vol if kind == "当日の出来高" else oi)
    lo, hi = min(path.price.min(), K) - 25, max(path.price.max(), K) + 25
    bk = bk[(bk.index >= lo) & (bk.index <= hi)].copy()
    bk.attrs["title"] = f"{kind}（枚{'、' + t[:2] + ':' + t[2:] + ' まで' if kind == '当日の出来高' else ''}）"
    fig = _path_oi_fig(path.time, path.price, K, bk, "SPX（1 分足、米東部時間。破線は K）", xtype="time")
    if left > 0:
        fig.add_vline(x=pd.Timestamp(day) + pd.Timedelta(minutes=16 * 60 - left), line=dict(color=C_MUTED, width=1.5), row=1, col=1)
    fig.update_yaxes(range=[lo, hi])
    fig.update_xaxes(tickformat="%H:%M", row=1, col=1)
    st.plotly_chart(fig, use_container_width=True)

    if left > 0 and np.isfinite(z["s"]):
        st.subheader("モデル: この時刻にヘッジ需要が値動きを変える大きさ")
        c = st.columns(3)
        f_oi = c[0].slider("建玉のうちヘッジ主体の買い持ち比率", -1.0, 1.0, 0.25, 0.05, key="us_oi")
        f_v = c[1].slider("当日出来高のうちヘッジ主体の買い越し比率", -0.2, 0.2, 0.0, 0.01, key="us_v",
                          help="当日の新規・決済と売り買いの別は公開されていないため、符号も大きさも仮定")
        e_us = c[2].number_input("価格弾性：ES 1,000枚で動く %", value=0.02, step=0.005, min_value=0.0, format="%.3f") / 1e5
        ks = oi.index.to_numpy(float)
        Q = 2.0 * (f_oi * oi.sum(axis=1).to_numpy() + f_v * vol.reindex(oi.index).fillna(0).sum(axis=1).to_numpy())  # SPX ×100 ÷ ES ×50 = 2 枚
        F = z["F"]
        S = np.linspace(F * (1 - 3 * z["s"]), F * (1 + 3 * z["s"]), 401)
        tau = left / 390 / ph.US_YEAR
        p, v, _ = pn.coeffs(S, ks, Q, e_us, z["s"] / np.sqrt(tau), tau)
        f2 = go.Figure(go.Scatter(x=S, y=v / (z["s"] / np.sqrt(tau)), mode="lines", line=dict(color=C_CALL, width=2),
                                  hovertemplate="%{x:,.0f}: %{y:.2f}<extra></extra>"))
        f2.add_vline(x=F, line=dict(color=C_MUTED, width=1.5), annotation_text="その時刻の SPX")
        f2.add_hline(y=1, line=dict(color=C_K, width=1, dash="dot"))
        f2.update_layout(height=280, margin=dict(l=10, r=10, t=25, b=10), yaxis_title="実効ボラ ÷ 元のボラ")
        f2.update_xaxes(tickformat=",.0f", title="SPX")
        st.plotly_chart(f2, use_container_width=True)

    f = ph.DIR / "us_close_test.csv"
    if f.exists():
        st.subheader("SPX の終値は、きりのよい行使価格に寄るか")
        T = pd.read_csv(f)
        T["near"] *= 100
        T = T.rename(columns={"period": "期間", "step": "行使価格の刻み", "n": "日数", "near": "刻みの倍数の近くで引けた割合（%）", "z": "z 値"})
        st.dataframe(T.style.format({"刻みの倍数の近くで引けた割合（%）": "{:.1f}", "z 値": "{:+.2f}"}), hide_index=True, use_container_width=True)
        st.caption("「近く」は、刻みの倍数から刻みの 10% 以内（例: 刻み 50 なら ±5 pt）です。偏りがなければ 20% になり、|z| ≥ 2 が偏りの目安です。")
    st.caption("SPXW（引け決済）のみ。出所: Yahoo Finance（気配・出来高は約 15 分遅れ、建玉は前営業日分）。売り買いの別と新規・決済の別は公開されていません。"
               "日経平均の SQ と違い、満期の瞬間まで先物と現物が取引されるため、モデルの前提には近い市場です。")
