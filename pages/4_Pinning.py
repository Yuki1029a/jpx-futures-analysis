"""満期ピンニング: 建玉とヘッジ需要から、SQ に向けて価格が行使価格に吸い寄せられる強さを試算する。

モデル: data/pinning.py（Avellaneda & Lipkin, 2003 型）。データ: J-Quants 日経225オプション日次（建玉・IV・日経平均）
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

from data import jquants_options as jq
from data import pinning as pn
from ui import pinning_section as sec

st.set_page_config(page_title="満期ピンニング", layout="wide")
_COL = {"call": "#2a78d6", "put": "#eb6834", "with": "#2a78d6", "without": "#888780"}
_REF_URL = "https://yosuke4061.com/new_toppage/powerword/option-expiration-pinning-theory/"
_PATHS = 6000
_TAUS = {"1営業日前": 1.0, "半日前": 0.5, "1時間前": 1 / 5.5, "10分前": 1 / 33}


@st.cache_data(ttl=600, show_spinner=False)
def _days(n: int = 5) -> list[str]:
    out = []
    for d in pd.bdate_range(end=pd.Timestamp.now(tz="Asia/Tokyo").tz_localize(None).normalize(), periods=15)[::-1]:
        if jq.load_day(d.strftime("%Y%m%d")) is not None:
            out.append(d.strftime("%Y%m%d"))
            if len(out) >= n:
                break
    return out


@st.cache_data(ttl=600, show_spinner=False)
def _book(day: str) -> pd.DataFrame:
    return jq.load_day(day)


def _cm(cm: str) -> str:
    return f"20{cm[:2]}年{int(cm[2:])}月限"


def _atm_iv(g: pd.DataFrame, u: float) -> float:
    x = g[(g.strike - u).abs() == (g.strike - u).abs().min()]
    return float(x.iv.mean()) / 100.0


@st.cache_data(show_spinner=False)
def _sim(S0, K, Q, E, sig, tau0, seed=0):
    return pn.simulate(S0, np.array(K), np.array(Q), E, sig, tau0, n_paths=_PATHS, seed=seed)


def _profile_fig(S, K, oi_c, oi_p, Q, E, sig, taus) -> go.Figure:
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, row_heights=[0.6, 0.4], vertical_spacing=0.08,
                        subplot_titles=("実効ボラ ÷ 元のボラ（1 未満なら値動きが抑えられる）", "建玉（枚）"))
    shades = ["#b9d4f3", "#86b3e8", "#4f8fdc", "#2a78d6", "#0f4c99"]
    for (name, tau), c in zip(taus.items(), shades):
        _, vol, _ = pn.coeffs(S, K, Q, E, sig, tau / pn.YEAR)
        fig.add_trace(go.Scatter(x=S, y=vol / sig, name=name, mode="lines", line=dict(color=c, width=2),
                                 hovertemplate="%{y:.2f}"), row=1, col=1)
    fig.add_trace(go.Bar(x=K, y=oi_c, name="コール建玉", marker_color=_COL["call"], hovertemplate="%{y:,.0f}枚"), row=2, col=1)
    fig.add_trace(go.Bar(x=K, y=oi_p, name="プット建玉", marker_color=_COL["put"], hovertemplate="%{y:,.0f}枚"), row=2, col=1)
    fig.update_layout(height=600, barmode="stack", hovermode="x unified", margin=dict(l=10, r=10, t=110, b=10),
                      legend=dict(orientation="h", y=0.99, yanchor="top", x=0, yref="container"), bargap=0.1)
    fig.update_xaxes(tickformat=",.0f")
    return fig


def _dist_fig(ST1, ST0, lo, hi) -> go.Figure:
    bins = np.linspace(lo, hi, 161)
    fig = go.Figure()
    for st_, name, c in ((ST0, "ヘッジ需要なし（対数正規）", _COL["without"]), (ST1, "ヘッジ需要あり", _COL["with"])):
        h, e = np.histogram(st_, bins=bins)
        fig.add_trace(go.Scatter(x=(e[1:] + e[:-1]) / 2, y=h / len(st_) * 100, name=name, mode="lines",
                                 line=dict(color=c, width=2, shape="hvh"), hovertemplate="%{y:.2f}%"))
    fig.update_layout(height=360, hovermode="x unified", margin=dict(l=10, r=10, t=30, b=10), yaxis_title="確率（%）",
                      legend=dict(orientation="h", y=1.12, x=0))
    fig.update_xaxes(tickformat=",.0f", title="SQ 時点の日経平均")
    return fig


def _nikkei_tab(E: float) -> None:
    days = _days()
    if not days:
        st.error("J-Quants の日次データが見つかりません。")
        return
    c = st.columns([1, 1, 1, 1])
    day = c[0].selectbox("基準日（建玉の日付）", days, format_func=lambda d: f"{d[:4]}/{d[4:6]}/{d[6:]}")
    df = _book(day)
    d0 = pd.Timestamp(day)
    sqd = df.groupby("cm").sqd.first().map(pd.Timestamp)
    cms = [m for m in sorted(sqd.index) if sqd[m] > d0][:3]
    cm = c[1].selectbox("限月", cms, format_func=_cm)
    phi_c = c[2].slider("コール建玉のうちヘッジ主体の買い持ち比率", -1.0, 1.0, 0.25, 0.05,
                        help="建玉のうち、デルタヘッジする主体（主にマーケットメイカー）が買い持ちしている割合。負は売り持ち")
    phi_p = c[3].slider("プット建玉のうちヘッジ主体の買い持ち比率", -1.0, 1.0, 0.25, 0.05)

    g = df[df.cm == cm]
    u = float(g.underpx.iloc[0])
    sig = _atm_iv(g, u)
    piv = g.pivot_table(index="strike", columns="option_type", values="oi", aggfunc="sum").fillna(0)
    piv = piv[(piv.index > u * 0.85) & (piv.index < u * 1.15)]
    K = piv.index.to_numpy(float)
    oi_c, oi_p = piv.get("CALL", 0 * K).to_numpy(float), piv.get("PUT", 0 * K).to_numpy(float)
    Q = phi_c * oi_c + phi_p * oi_p
    bdays = max(len(pd.bdate_range(d0 + pd.Timedelta(days=1), sqd[cm])) - 1, 0) + 0.5  # SQ 日の寄付まで（前日引け後の夜間を半日と数える）

    S = np.linspace(u * 0.95, u * 1.05, 801)
    taus = {f"残り{bdays:g}営業日": bdays, **{k: v for k, v in _TAUS.items() if v < bdays}}
    p_now, _, _ = pn.coeffs(np.array([u]), K, Q, E, sig, bdays / pn.YEAR)
    p_last, vol_last, _ = pn.coeffs(S, K, Q, E, sig, _TAUS["10分前"] / pn.YEAR)

    m = st.columns(4)
    m[0].metric("日経平均（基準日終値）", f"{u:,.0f}")
    m[1].metric("ATM の IV（σ）", f"{sig * 100:.1f}%")
    m[2].metric("ヘッジ圧力 p（現在値・今日）", f"{p_now[0]:+.3f}",
                help="p = E × Σ（ヘッジ主体の保有枚数 × S·Γ）。実効ボラは σ/(1+p)")
    i = int(np.argmax(np.abs(p_last)))
    m[3].metric("SQ 10分前の |p| 最大", f"{p_last[i]:+.2f}", f"{S[i]:,.0f} 円付近", delta_color="off")
    st.caption(f"{_cm(cm)}・SQ {sqd[cm]:%Y/%m/%d}（寄付）まで約 {bdays:g} 営業日  |  建玉: J-Quants（{day[:4]}/{day[4:6]}/{day[6:]}）")

    st.plotly_chart(_profile_fig(S, K, oi_c, oi_p, Q, E, sig, taus), use_container_width=True)

    st.subheader(f"SQ 時点の分布（モンテカルロ {_PATHS:,} 本）")
    c2 = st.columns([1, 1, 1, 1])
    start = c2[0].selectbox("出発時点", list(taus), index=min(1, len(taus) - 1),
                            help="満期のずっと前から始めると、ピンの効果は値動きのばらつきに埋もれて見えにくくなります")
    S0 = c2[1].number_input("出発点の日経平均", value=float(round(u, -1)), step=50.0)
    band = c2[2].number_input("行使価格からの許容幅（円）", value=25.0, step=5.0, min_value=1.0)
    tau0 = taus[start] / pn.YEAR
    sd = sig * np.sqrt(tau0) * S0
    near = (np.abs(K - S0) < 6 * sd + 500) & (np.abs(Q) >= 5)  # 経路が届かない遠い行使価格と、建玉がほぼ無い行使価格は外す
    ST1 = _sim(S0, tuple(K[near]), tuple(Q[near]), E, sig, tau0)
    ST0 = _sim(S0, tuple(K[near]), tuple(Q[near]), 0.0, sig, tau0)
    st.plotly_chart(_dist_fig(ST1, ST0, S0 - 3 * sd, S0 + 3 * sd), use_container_width=True)
    pr = pd.DataFrame({"行使価格": K, "建玉（C＋P）": oi_c + oi_p, "ヘッジ需要あり": pn.pin_prob(ST1, K, band) * 100,
                       "なし": pn.pin_prob(ST0, K, band) * 100})
    pr = pr[((pr["行使価格"] - S0).abs() < 2 * sd) & (pr["建玉（C＋P）"] >= 100)]
    pr = pr.sort_values("ヘッジ需要あり", ascending=False).head(10)
    pr["差（pt）"] = pr["ヘッジ需要あり"] - pr["なし"]
    st.markdown(f"**行使価格 ±{band:g} 円で SQ を迎える確率（%、建玉 100 枚以上の上位 10）**")
    st.dataframe(pr.style.format({"行使価格": "{:,.0f}", "建玉（C＋P）": "{:,.0f}", "ヘッジ需要あり": "{:.1f}", "なし": "{:.1f}",
                                  "差（pt）": "{:+.1f}"}), hide_index=True, use_container_width=True)
    st.caption("日経平均の SQ は、SQ 日の構成銘柄の始値（寄付の一回の板寄せ）から算出されます。満期限月の先物・オプションの取引は前営業日の日中立会で終わり、"
               "その後のヘッジは翌限月の先物（夜間立会と、08:45 からの日中立会）でしか行えず、06:00〜08:45 は取引がありません。"
               "満期直前まで連続でヘッジできるという前提は成り立たないため、結果は前提（比率・価格弾性）に対する感応度として読んでください。")


def _single_tab(E_default: float) -> None:
    c = st.columns(3)
    K = c[0].number_input("行使価格 K", value=58000.0, step=125.0)
    S0 = c[0].number_input("現在値 S", value=58100.0, step=25.0)
    Q = c[1].number_input("ヘッジ主体の保有枚数 Q（買い持ち＋、売り持ち−）", value=2000.0, step=100.0)
    sig = c[1].number_input("σ（年率 %）", value=25.0, step=0.5) / 100
    hours = c[2].number_input("満期までの時間（取引時間、時間）", value=5.5, step=0.5, min_value=0.05)
    E = c[2].number_input("価格弾性（先物1,000枚で動く %）", value=E_default * 1e5, step=0.01, format="%.3f") / 1e5
    tau = hours / 5.5 / pn.YEAR
    p, vol, mu = pn.coeffs(np.array([S0]), [K], [Q], E, sig, tau)
    p_k, _, _ = pn.coeffs(np.array([K]), [K], [Q], E, sig, tau)
    m = st.columns(4)
    m[0].metric("p（S で）", f"{p[0]:+.3f}")
    m[1].metric("実効ボラ（S で）", f"{vol[0] * 100:.1f}%", f"{(vol[0] / sig - 1) * 100:+.0f}%", delta_color="off")
    m[2].metric("p（K で）", f"{p_k[0]:+.3f}", help="K ちょうどでの値。ATM では p ≈ E·Q / (σ√(2πτ))")
    k = float(pn.kappa_single(p_k, tau)[0])
    m[3].metric("κ（K で、満期直前の近似）", f"{k:,.3g}/年", help="ドリフト ≈ −κ·ln(S/K)。κ = p²(2+p)/(2τ(1+p)³)。乖離が 1/e に縮むまでの時間は 1/κ 年")
    ST1 = _sim(S0, (K,), (Q,), E, sig, tau, seed=1)
    ST0 = _sim(S0, (K,), (Q,), 0.0, sig, tau, seed=1)
    sd = sig * np.sqrt(tau) * S0
    st.plotly_chart(_dist_fig(ST1, ST0, S0 - 3 * sd, S0 + 3 * sd), use_container_width=True)
    st.markdown(f"K ±25 円で満期: ヘッジ需要あり **{pn.pin_prob(ST1, [K], 25)[0] * 100:.1f}%**、"
                f"なし {pn.pin_prob(ST0, [K], 25)[0] * 100:.1f}%")


def main() -> None:
    st.title("満期ピンニング")
    st.sidebar.title("満期ピンニング")
    e_pct = st.sidebar.number_input("価格弾性：先物（ラージ換算）1,000枚の売買で日経平均が動く幅（%）", value=0.05, step=0.01,
                                    min_value=0.0, format="%.3f",
                                    help="E = この値 ÷ 100 ÷ 1,000（1 枚あたりの対数価格変化）。オプション 1 枚のデルタ 1 = ラージ 1 枚")
    E = e_pct / 100 / 1000
    if st.sidebar.button("最新データに更新", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
    st.caption(f"Avellaneda & Lipkin (2003) 型のモデルを日経225オプションの建玉に当てはめた試算です。参考: [解説記事]({_REF_URL})")

    t1, t2, t3, t4 = st.tabs(["日経225（これからの SQ）", "満期済み SQ の検証", "米国 0DTE（SPX）", "単一行使価格の試算"])
    with t1:
        _nikkei_tab(E)
    with t2:
        sec.expired_tab(E)
    with t3:
        sec.us_tab()
    with t4:
        _single_tab(E)

    with st.expander("式と定義"):
        st.markdown(r"""
- **前提**: 対数価格 $x=\ln S$ は外生の注文で $dx=\sigma\,dW$ と動く。ヘッジ主体が先物を $dN$ 枚買うと、価格は $E\,dN$ だけ上がる（$E$ = 価格弾性）。
- **ヘッジ主体**: 行使価格 $K_i$ のオプションを $Q_i$ 枚買い持ち（負は売り持ち）し、デルタ中立のため先物を $N=-\sum_i Q_i\Delta_i$ 枚持つ。
- **ヘッジ圧力**: $g_i=\partial\Delta_i/\partial x=S\Gamma_i=\varphi(d_1)/(\sigma\sqrt{\tau})$、$p=E\sum_i Q_i g_i$。
- **結果**: $dx=\dfrac{\sigma}{1+p}\,dW-\dfrac{E}{1+p}\sum_i Q_i\Big[\partial_t\Delta_i+\tfrac12\,\partial_x g_i\,\dfrac{\sigma^2}{(1+p)^2}\Big]dt$
  - 実効ボラ $\sigma/(1+p)$。ATM では $g\approx 1/(\sigma\sqrt{2\pi\tau})$ なので、満期（$\tau\to0$）に向けて $p\to\infty$、値動きが止まる。
  - 単一行使価格・満期直前の近似で、ドリフト $\approx-\kappa\ln(S/K)$、$\kappa=\dfrac{p^2(2+p)}{2\tau(1+p)^3}$。
  - 売り持ち（$p<0$）では実効ボラが上がる。$1+p\le0$ ではモデルが破綻するため、計算では $1+p\ge0.05$ で打ち切る。
- **置いている仮定**: 金利・配当 0、σ は全行使価格共通（ATM の IV）、1 年 = 250 営業日、1 営業日 = 5.5 時間（取引時間）。
  比率と価格弾性は観測できないため、利用者が置く仮定です。
""")


main()
