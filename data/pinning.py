"""満期ピンニングの計算（Avellaneda & Lipkin, 2003 型のヘッジ需要モデル）。

モデル（x = ln S、時間は年、1 年 = YEAR 営業日）
  外生の値動き      : dx = σ dW
  ヘッジ需要の影響  : dx に E·dN が加わる。N はヘッジ主体の先物保有枚数、E は 1 枚あたりの対数価格変化
  ヘッジ主体の保有  : 行使価格 K_i のオプションを Q_i 枚買い持ち（Q_i < 0 は売り持ち）し、N = −Σ Q_i Δ_i
定義
  g_i = ∂Δ_i/∂x = S·Γ_i = φ(d1)/(σ√τ)                     （1 % 動いたときのデルタ変化 ÷ 0.01）
  p   = E·Σ Q_i g_i                                         （ヘッジ圧力。無次元）
結果（伊藤の公式を dΔ に当て、dx について解く）
  dx = σ/(1+p) dW − E·Σ Q_i [∂_t Δ_i + ½ ∂_x g_i · σ²/(1+p)²] /(1+p) dt
  ・実効ボラ σ/(1+p)   … p > 0（買い持ち）なら下がり、p < 0（売り持ち）なら上がる
  ・ドリフト            … 単一行使価格・満期直前の近似で −κ·ln(S/K)、κ = p²(2+p) / (2τ(1+p)³)
デルタ・ガンマはプットもコールも同じ（Δ_put = Δ_call − 1）ので、建玉はプットとコールを合算して使う。
金利・配当は 0、σ は全行使価格で共通（ATM の IV）とする。
"""
from __future__ import annotations

import numpy as np
from scipy.special import ndtr

YEAR = 250.0
MIN_DENOM = 0.05  # 1+p の下限。売り持ちが大きく 1+p ≤ 0 になる領域ではモデルが破綻するため打ち切る


def _phi(z: np.ndarray) -> np.ndarray:
    return np.exp(-0.5 * z * z) / np.sqrt(2.0 * np.pi)


def greeks(x: np.ndarray, K: np.ndarray, sig: float, tau: float):
    """x（ln S、形 (n,)）× 行使価格（形 (m,)）の g, ∂_tΔ, ∂_x g（形 (n, m)）。"""
    s = sig * np.sqrt(tau)
    m = x[:, None] - np.log(K)[None, :]
    d1 = (m + 0.5 * sig * sig * tau) / s
    g = _phi(d1) / s
    dt = g * (m / (2.0 * tau) - sig * sig / 4.0)
    gx = -g * d1 / s
    return g, dt, gx


def pressure(S, K, Q, E: float, sig: float, tau: float) -> np.ndarray:
    """ヘッジ圧力 p(S) = E·Σ Q_i g_i。"""
    x = np.log(np.atleast_1d(np.asarray(S, float)))
    g, _, _ = greeks(x, np.asarray(K, float), sig, tau)
    return E * g @ np.asarray(Q, float)


def coeffs(S, K, Q, E: float, sig: float, tau: float):
    """(p, 実効ボラ, ドリフト) を S ごとに返す。ドリフトは年率の対数価格変化。"""
    x = np.log(np.atleast_1d(np.asarray(S, float)))
    Q = np.asarray(Q, float)
    g, dt, gx = greeks(x, np.asarray(K, float), sig, tau)
    p = E * g @ Q
    den = np.maximum(1.0 + p, MIN_DENOM)
    vol = sig / den
    mu = -E * (dt @ Q + 0.5 * (gx @ Q) * vol * vol) / den
    return p, vol, mu


def kappa_single(p: np.ndarray, tau: float) -> np.ndarray:
    """単一行使価格・満期直前の近似での引き戻しの速さ κ（年率）。ドリフト ≈ −κ·ln(S/K)。"""
    p = np.asarray(p, float)
    return p * p * (2.0 + p) / (2.0 * tau * (1.0 + p) ** 3)


def simulate(S0: float, K, Q, E: float, sig: float, tau0: float, n_paths: int = 4000, n_steps: int = 200,
             tau_min: float = 1.0 / (YEAR * 330.0), seed: int = 0) -> np.ndarray:
    """満期時点の S の分布（モンテカルロ）。E=0 なら対数正規（ドリフトなし）と同じ。

    時間刻みは √τ で等間隔（満期直前ほど細かい）。τ_min（既定は約 1 分）で止める。
    """
    rng = np.random.default_rng(seed)
    K = np.asarray(K, float)
    Q = np.asarray(Q, float)
    taus = (np.linspace(np.sqrt(tau0), np.sqrt(tau_min), n_steps + 1)) ** 2
    x = np.full(n_paths, np.log(S0))
    for t0, t1 in zip(taus[:-1], taus[1:]):
        h = t0 - t1
        if E == 0.0 or not len(K):
            x += sig * np.sqrt(h) * rng.standard_normal(n_paths)
            continue
        g, dt, gx = greeks(x, K, sig, t0)
        p = E * g @ Q
        den = np.maximum(1.0 + p, MIN_DENOM)
        vol = sig / den
        mu = -E * (dt @ Q + 0.5 * (gx @ Q) * vol * vol) / den
        x += mu * h + vol * np.sqrt(h) * rng.standard_normal(n_paths)
    return np.exp(x)


def pin_prob(ST: np.ndarray, K, band: float) -> np.ndarray:
    """各行使価格の ±band 以内で満期を迎える確率。"""
    K = np.asarray(K, float)
    return (np.abs(ST[:, None] - K[None, :]) <= band).mean(axis=0)
