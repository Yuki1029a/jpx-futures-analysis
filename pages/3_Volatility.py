"""ボラティリティ: 理論ボラ（JPX 基準ボラティリティ）と日経平均のリアライズドボラの日次比較。

データ: data/vol_series.py（J-Quants 日経225オプション日次。翌営業日の朝に前営業日分が入る）
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

from data import vol_series

st.set_page_config(page_title="ボラティリティ", layout="wide")
_COL = {"theo": "#2a78d6", "rv": "#eb6834", "diff": "#888780"}
_SPANS = {"3か月": 3, "6か月": 6, "1年": 12, "3年": 36, "全期間": None}


@st.cache_data(ttl=300, show_spinner=False)
def _load() -> pd.DataFrame:
    return vol_series.load()


def _cm(cm: str) -> str:
    return f"20{cm[:2]}年{int(cm[2:])}月限" if len(cm) == 4 else "-"


def _metric(col, label: str, s: pd.Series, unit: str, help_: str) -> None:
    now, prev = s.iloc[-1], s.iloc[-2]
    if pd.isna(now):
        col.metric(label, "-", help=help_)
        return
    # ボラの上下に良し悪しは無いため、前日差は色を付けない
    col.metric(label, f"{now:.1f}{unit}", None if pd.isna(prev) else f"{now - prev:+.1f}pt", delta_color="off", help=help_)


def _chart(v: pd.DataFrame, n: int) -> go.Figure:
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, row_heights=[0.7, 0.3], vertical_spacing=0.08,
                        subplot_titles=("年率 %", f"差（理論ボラ − RV{n}、pt）"))
    fig.add_trace(go.Scatter(x=v.index, y=v.basevol, name="理論ボラ", mode="lines", line=dict(color=_COL["theo"], width=2),
                             hovertemplate="%{y:.1f}%"), row=1, col=1)
    fig.add_trace(go.Scatter(x=v.index, y=v[f"rv{n}"], name=f"リアライズドボラ RV{n}", mode="lines",
                             line=dict(color=_COL["rv"], width=2), hovertemplate="%{y:.1f}%"), row=1, col=1)
    fig.add_trace(go.Bar(x=v.index, y=v.basevol - v[f"rv{n}"], name="差", marker_color=_COL["diff"], showlegend=False,
                         hovertemplate="%{y:+.1f}pt"), row=2, col=1)
    fig.update_layout(height=520, hovermode="x unified", margin=dict(l=10, r=10, t=60, b=10), bargap=0.2,
                      legend=dict(orientation="h", y=1.14, x=0))
    fig.update_xaxes(hoverformat="%Y/%m/%d", tickformat="%Y/%m/%d")
    fig.update_yaxes(rangemode="tozero", row=1, col=1)
    return fig


def _table(s: pd.DataFrame, rows: int) -> pd.DataFrame:
    t = s.tail(rows).iloc[::-1]
    out = pd.DataFrame({"日付": t.index.strftime("%Y/%m/%d"), "日経平均": t.underpx.map("{:,.2f}".format),
                        "前日比%": ((s.underpx.pct_change() * 100).reindex(t.index)).map("{:+.2f}".format),
                        "理論ボラ%": t.basevol.map("{:.1f}".format), "対象限月": t.cm.map(_cm)})
    for n in vol_series.RV_WINDOWS:
        out[f"RV{n}%"] = t[f"rv{n}"].map("{:.1f}".format)
    out["理論−RV20"] = (t.basevol - t.rv20).map("{:+.1f}".format)
    return out


def main() -> None:
    st.title("ボラティリティ（日経225）")
    with st.spinner("データ読み込み中..."):
        s = _load()
    if len(s) < 2:
        st.error("ボラティリティの日次データがありません（scripts/fetch_jquants_options.py で作成します）")
        st.stop()

    st.sidebar.title("ボラティリティ")
    n = st.sidebar.radio("リアライズドボラの日数", vol_series.RV_WINDOWS, index=vol_series.RV_WINDOWS.index(20),
                         format_func=lambda x: f"{x}営業日", horizontal=True)
    span = st.sidebar.selectbox("表示期間", list(_SPANS), index=1)
    if st.sidebar.button("最新データに更新", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

    last = s.index[-1]
    st.caption(f"基準日: {last:%Y/%m/%d}（理論ボラの対象: {_cm(s.cm.iloc[-1])}）  |  前営業日分を翌朝に更新  |  出所: J-Quants")
    if len(pd.bdate_range(last, pd.Timestamp.now(tz="Asia/Tokyo").tz_localize(None).normalize())) > 4:
        st.warning(f"最新データが {last:%Y/%m/%d} で止まっています。連休中でなければ、取得ジョブの確認が必要です。")

    c = st.columns(4)
    _metric(c[0], "理論ボラ", s.basevol, "%", "JPX が理論価格の計算に使う基準ボラティリティ（ATM のプット IV とコール IV の平均、年率）")
    _metric(c[1], f"実現 RV{n}", s[f"rv{n}"], "%", f"リアライズドボラ。日経平均終値の直近 {n} 営業日の値動きから計算（年率）")
    _metric(c[2], f"理論 − RV{n}", s.basevol - s[f"rv{n}"], "pt", "正なら、オプションが直近の実際の値動きより大きい変動を織り込んでいる")
    c[3].metric("1日換算（1σ）", f"±{s.basevol.iloc[-1] / 100 / vol_series.ANNUAL ** 0.5 * s.underpx.iloc[-1]:,.0f}円",
                help="日経平均 × 理論ボラ ÷ √250。1 日の値動きの標準偏差（1σ）にあたる")

    m = _SPANS[span]
    st.plotly_chart(_chart(s if m is None else s[s.index >= last - pd.DateOffset(months=m)], n), use_container_width=True)

    st.subheader("日次一覧（直近 30 営業日）")
    st.dataframe(_table(s, 30), hide_index=True, use_container_width=True)

    with st.expander("定義"):
        st.markdown(
            "- **理論ボラ** = （ATM のプット IV ＋ ATM のコール IV）÷ 2。JPX が理論価格の計算に使う基準ボラティリティで、"
            "IV は清算値ベースの年率です。対象は期近限月で、SQ 週は翌限月に切り替わります。そのため切替日は、相場と無関係に値が動くことがあります。\n"
            "- **リアライズドボラ RV_n** = √(250 × 直近 n 営業日の日次対数収益率の不偏分散)。日次収益率は日経平均の終値どうしの ln(当日 ÷ 前日) です。"
            "夜間を含む日中の往復の値動きは反映しません。\n"
            "- **比較時の注意**: 理論ボラは満期までの将来、RV は過去 n 営業日の値です。期間が重ならないため、差は割高・割安の目安にとどまります。")


main()
