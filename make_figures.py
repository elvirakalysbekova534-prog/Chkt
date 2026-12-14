# -*- coding: utf-8 -*-
"""Построение иллюстраций (matplotlib) для пояснительной записки и презентации.
Автор: Али уулу Эшполот. Научный руководитель: Толобаева Кылымкан."""

import os
os.environ.setdefault("MPLCONFIGDIR", "/home/user/.mplcache")

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from core import solve, hurwicz_scores, regret_matrix
from demo_data import (MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS,
                       STRATEGIES_SHORT, STATES_SHORT)

OUT = os.path.join(os.path.dirname(__file__), "..", "docs", "figures")
os.makedirs(OUT, exist_ok=True)

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 11,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "figure.dpi": 200,
})

C = {"wald": "#1f4e79", "laplace": "#2e75b6", "bayes": "#c00000",
     "savage": "#7f6000", "hurwicz": "#548235", "comp": "#7030a0"}

R = solve(MATRIX, PROBS, ALPHA, GEN_WEIGHTS, CRITERIA_COSTS)
A = np.array(MATRIX)


def save(fig, name):
    path = os.path.join(OUT, name)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("saved", name)


# 1. Матрица полезностей (тепловая карта) -------------------------------------
def fig_matrix():
    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    vmax = np.abs(A).max()
    im = ax.imshow(A, cmap="RdYlGn", vmin=-vmax, vmax=vmax, aspect="auto")
    ax.set_xticks(range(A.shape[1]), STATES_SHORT)
    ax.set_yticks(range(A.shape[0]), STRATEGIES_SHORT)
    ax.set_xlabel("Состояния внешней среды")
    ax.set_ylabel("Стратегии (решения)")
    ax.set_title("Матрица полезностей aᵢⱼ (ожидаемая прибыль, млн сом)")
    for i in range(A.shape[0]):
        for j in range(A.shape[1]):
            ax.text(j, i, f"{A[i, j]:+.0f}", ha="center", va="center",
                    fontsize=13, fontweight="bold",
                    color="white" if abs(A[i, j]) > vmax * 0.6 else "#222222")
    for j, p in enumerate(PROBS):
        ax.text(j, -0.62, f"p = {p:g}".replace(".", ","), ha="center", va="center",
                fontsize=10, color="#333333", style="italic")
    cb = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.03)
    cb.set_label("Прибыль, млн сом")
    save(fig, "fig1_matrix.png")


# 2. Матрица сожалений --------------------------------------------------------
def fig_regret():
    Rm = R.regret
    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    im = ax.imshow(Rm, cmap="OrRd", aspect="auto")
    ax.set_xticks(range(Rm.shape[1]), STATES_SHORT)
    ax.set_yticks(range(Rm.shape[0]), STRATEGIES_SHORT)
    ax.set_xlabel("Состояния внешней среды")
    ax.set_ylabel("Стратегии (решения)")
    ax.set_title("Матрица сожалений rᵢⱼ = maxᵢ aᵢⱼ − aᵢⱼ  (критерий Сэвиджа)")
    for i in range(Rm.shape[0]):
        for j in range(Rm.shape[1]):
            ax.text(j, i, f"{Rm[i, j]:.0f}", ha="center", va="center",
                    fontsize=13, fontweight="bold",
                    color="white" if Rm[i, j] > Rm.max() * 0.55 else "#222222")
    for i, s in enumerate(R.scores["savage"]):
        ax.text(Rm.shape[1] - 0.35, i, f"max = {s:.0f}", va="center", ha="left",
                fontsize=11, fontweight="bold", color="#7f6000")
    ax.set_xlim(-0.5, Rm.shape[1] + 0.9)
    save(fig, "fig2_regret.png")


# 3. Лепестковая диаграмма нормированных оценок -------------------------------
def fig_radar():
    keys = ["wald", "laplace", "bayes", "hurwicz", "savage"]
    labels = ["Вальд", "Лаплас", "Байес", "Гурвиц", "Сэвидж"]
    n = len(keys)
    ang = np.linspace(0, 2 * np.pi, n, endpoint=False).tolist()
    ang += ang[:1]
    fig, ax = plt.subplots(figsize=(6.6, 6.2), subplot_kw=dict(polar=True))
    colors = ["#1f4e79", "#c00000", "#548235", "#7030a0"]
    markers = ["o", "s", "^", "D"]
    for i in range(A.shape[0]):
        vals = [R.normalized[k][i] for k in keys]
        vals += vals[:1]
        ax.plot(ang, vals, color=colors[i], lw=2.3, marker=markers[i], ms=5,
                label=STRATEGIES_SHORT[i])
        ax.fill(ang, vals, color=colors[i], alpha=0.08)
    ax.set_xticks(ang[:-1], labels, fontsize=11)
    ax.set_ylim(0, 1.05)
    ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0], ["0,2", "0,4", "0,6", "0,8", "1,0"], fontsize=8)
    ax.set_title("Профили стратегий по нормированным оценкам критериев\n(1 — лучшая оценка среди стратегий)", pad=24)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.06), ncol=4, frameon=False)
    save(fig, "fig3_radar.png")


# 4. Критерий Гурвица: линии H(alpha) и критическая точка ---------------------
def fig_hurwicz():
    alphas = np.linspace(0, 1, 201)
    fig, ax = plt.subplots(figsize=(7.8, 4.8))
    colors = ["#1f4e79", "#c00000", "#548235", "#7030a0"]
    for i in range(A.shape[0]):
        h = [hurwicz_scores(A, a)[i] for a in alphas]
        ax.plot(alphas, h, color=colors[i], lw=2.4, label=STRATEGIES_SHORT[i])
    if R.alpha_star is not None:
        a_s = R.alpha_star
        hs = hurwicz_scores(A, a_s)
        ax.axvline(a_s, color="#7f6000", ls="--", lw=1.6)
        ax.scatter([a_s], [hs.max()], s=60, color="#7f6000", zorder=5)
        ax.annotate(f"α* ≈ {a_s:.3f}".replace(".", ",") + "\nсмена лидера", xy=(a_s, hs.max()),
                    xytext=(a_s - 0.30, hs.max() + 5), fontsize=10, color="#7f6000",
                    fontweight="bold",
                    arrowprops=dict(arrowstyle="->", color="#7f6000"))
    ax.axvline(ALPHA, color="#333333", ls=":", lw=1.4)
    ax.text(ALPHA + 0.012, ax.get_ylim()[0] + 1, f"принято α = {ALPHA:g}".replace(".", ","),
            fontsize=10, color="#333333", rotation=90, va="bottom")
    ax.set_xlabel("Коэффициент склонности к риску α  (0 — пессимизм, 1 — оптимизм)")
    ax.set_ylabel("Оценка Hᵢ(α), млн сом")
    ax.set_title("Критерий Гурвица: Hᵢ(α) = α·maxⱼaᵢⱼ + (1−α)·minⱼaᵢⱼ")
    ax.grid(alpha=0.3)
    ax.legend(ncol=4, frameon=False, loc="upper left")
    save(fig, "fig4_hurwicz.png")


# 5. Столбчатые диаграммы оценок по критериям ---------------------------------
def fig_bars():
    fig, axes = plt.subplots(1, 3, figsize=(13.2, 4.2))
    x = np.arange(A.shape[0])
    sets = [
        ("wald", "Критерий Вальда (max →)", True),
        ("laplace", "Критерий Лапласа (max →)", True),
        ("bayes", "Критерий Байеса (max →)", True),
        ("savage", "Критерий Сэвиджа (min →)", False),
        ("hurwicz", f"Критерий Гурвица, α = {ALPHA:g} (max →)".replace(".", ","), True),
        ("comp", "Взвешенная оценка (max →)", True),
    ]
    panels = [(sets[0], sets[1], sets[2]), (sets[3], sets[4], None), (sets[5], None, None)]
    for ax, (s1, s2, s3) in zip(axes, panels):
        for item in (s1, s2, s3):
            if item is None:
                continue
            key, title, maximize = item
            vals = R.weighted if key == "comp" else R.scores[key]
            best = R.best_weighted if key == "comp" else R.best[key]
            cols = ["#c00000" if i in best else "#9dc3e6" for i in range(len(vals))]
            bottom = min(0, vals.min()) if vals.min() < 0 else 0
            ax.bar(x, vals, color=cols, width=0.62, bottom=0, zorder=3)
            ax.axhline(0, color="#444444", lw=1)
            for i, v in enumerate(vals):
                ax.text(i, v + (0.02 * (vals.max() - min(0, vals.min())) if v >= 0
                                else -0.02 * (vals.max() - min(0, vals.min()))),
                        f"{v:.2f}".replace(".", ","), ha="center",
                        va="bottom" if v >= 0 else "top", fontsize=9)
            ax.set_title(title, fontsize=11)
            ax.set_xticks(x, STRATEGIES_SHORT)
            ax.grid(axis="y", alpha=0.3, zorder=0)
            ax.margins(y=0.18)
    axes[0].set_ylabel("Оценка, млн сом / баллы")
    fig.suptitle("Оценки стратегий по всем критериям (красным выделены оптимальные)",
                 fontsize=13, fontweight="bold", y=1.02)
    fig.tight_layout()
    save(fig, "fig5_bars.png")


# 6. Устойчивость байесовского решения ---------------------------------------
def fig_stability():
    p1 = np.linspace(0.02, 0.55, 200)
    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    base = np.array(PROBS, dtype=float)
    colors = ["#1f4e79", "#c00000", "#548235", "#7030a0"]
    for i in range(A.shape[0]):
        vals = []
        for x1 in p1:
            scale = (1 - x1) / (1 - base[0])
            p = np.array([x1, *[base[j] * scale for j in range(1, 4)]])
            vals.append(A[i] @ p)
        ax.plot(p1, vals, color=colors[i], lw=2.3, label=STRATEGIES_SHORT[i])
    crit = R.stability.get("bayes_p1_crit")
    if crit:
        b_at = A @ np.array([crit, *[base[j] * (1 - crit) / (1 - base[0]) for j in range(1, 4)]])
        ax.axvline(crit, color="#7f6000", ls="--", lw=1.6)
        ax.scatter([crit], [b_at.max()], color="#7f6000", s=55, zorder=5)
        lab = (f"p₁* = {crit:.3f}: A3 → A1\n(при p₁ = {PROBS[0]:g} лидер — A3)").replace(".", ",")
        ax.annotate(lab, xy=(crit, b_at.max()), xytext=(crit + 0.025, b_at.max() - 9),
                    fontsize=10, color="#7f6000", fontweight="bold",
                    arrowprops=dict(arrowstyle="->", color="#7f6000"))
    ax.axvline(PROBS[0], color="#333333", ls=":", lw=1.4)
    ax.set_xlabel("Вероятность состояния S1 (остальные вероятности масштабируются пропорционально)")
    ax.set_ylabel("Ожидаемая прибыль Bᵢ, млн сом")
    ax.set_title("Устойчивость решения по Байесу к ошибке оценки вероятностей")
    ax.grid(alpha=0.3)
    ax.legend(ncol=4, frameon=False, loc="upper left")
    save(fig, "fig6_stability.png")


# 7. Схема алгоритма -----------------------------------------------------------
def fig_scheme():
    fig, ax = plt.subplots(figsize=(8.2, 9.6))
    ax.set_xlim(0, 10); ax.set_ylim(0, 15); ax.axis("off")

    def box(x, y, w, h, text, fc="#dbe8f5", ec="#1f4e79", fs=10.5, bold=False):
        b = matplotlib.patches.FancyBboxPatch((x - w / 2, y - h / 2), w, h,
                                              boxstyle="round,pad=0.12,rounding_size=0.25",
                                              fc=fc, ec=ec, lw=1.6)
        ax.add_patch(b)
        ax.text(x, y, text, ha="center", va="center", fontsize=fs,
                fontweight="bold" if bold else "normal", wrap=True)

    def arrow(x1, y1, x2, y2, color="#1f4e79", style="-|>"):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle=style, color=color, lw=1.8,
                                    shrinkA=2, shrinkB=2))

    box(5, 14.2, 7.6, 1.15, "Начало\nВвод условий задачи", fc="#1f4e79", ec="#1f4e79", fs=11)
    ax.texts[-1].set_color("white")
    arrow(5, 13.55, 5, 12.75)
    box(5, 12.1, 8.0, 1.25, "Матрица полезностей A = (aᵢⱼ), i = 1…m, j = 1…n")
    arrow(5, 11.45, 5, 10.65)
    box(5, 10.0, 8.0, 1.25, "Вектор вероятностей состояний среды\np = (p₁…pₙ), Σpⱼ = 1")
    arrow(5, 9.35, 5, 8.55)

    # боковые критерии
    box(2.35, 7.65, 3.9, 1.15, "Критерий Вальда\nWᵢ = minⱼ aᵢⱼ", fc="#eef3fa")
    box(7.65, 7.65, 3.9, 1.15, "Критерий Лапласа\nLᵢ = 1/n Σ aᵢⱼ", fc="#eef3fa")
    box(2.35, 5.95, 3.9, 1.15, "Критерий Байеса\nBᵢ = Σ pⱼ aᵢⱼ", fc="#fdecec", ec="#c00000")
    box(7.65, 5.95, 3.9, 1.15, "Матрица сожалений rᵢⱼ = max aᵢⱼ − aᵢⱼ\nСэвидж: Sᵢ = maxⱼ rᵢⱼ", fc="#fdf3dc", ec="#7f6000", fs=9.5)
    for x0 in (2.35, 7.65):
        arrow(5, 9.35, x0, 8.25) if x0 < 5 else arrow(5, 9.35, x0, 8.25)

    arrow(2.35, 7.05, 2.35, 6.55)
    arrow(7.65, 7.05, 7.65, 6.55)

    box(5, 4.25, 5.2, 1.25, "Критерий Гурвица\nHᵢ = α·max aᵢⱼ + (1−α)·min aᵢⱼ,  α∈[0;1]", fc="#eaf3e0", ec="#548235")
    arrow(2.35, 5.35, 5, 4.9)
    arrow(7.65, 5.35, 5, 4.9)

    arrow(5, 3.6, 5, 2.85)
    box(5, 2.2, 8.2, 1.25, "Выбор оптимальной стратегии A*\nпо правилу: max для Вальда/Лапласа/Байеса/Гурвица,\nmin — для Сэвиджа")
    arrow(5, 1.55, 5, 1.05)
    box(5, 0.55, 6.4, 1.0, "Визуализация и анализ устойчивости\n(радар, профили α, карты решений)", fc="#f1e8f7", ec="#7030a0", fs=10)
    ax.set_title("Схема алгоритма многокритериального выбора в условиях риска",
                 fontsize=13, fontweight="bold", pad=8)
    save(fig, "fig7_scheme.png")


# 8. Карта «риск — доходность» -------------------------------------------------
def fig_risk_return():
    p = np.array(PROBS, dtype=float)
    mu = A @ p
    sigma = np.sqrt(((A - mu[:, None]) ** 2) @ p)
    cv = sigma / np.maximum(np.abs(mu), 1e-9)
    fig, ax = plt.subplots(figsize=(7.4, 5.2))
    colors = ["#1f4e79", "#c00000", "#548235", "#7030a0"]
    for i in range(A.shape[0]):
        ax.scatter(sigma[i], mu[i], s=260, color=colors[i], alpha=0.9, zorder=5,
                   edgecolor="white", linewidth=1.6)
        ax.annotate(STRATEGIES_SHORT[i], (sigma[i], mu[i]),
                    xytext=(sigma[i], mu[i] + 0.34), fontsize=13, ha="center",
                    fontweight="bold", color=colors[i])
        ax.annotate(f"σ = {sigma[i]:.1f}, CV = {cv[i]:.2f}".replace(".", ","),
                    (sigma[i], mu[i]), xytext=(sigma[i], mu[i] - 0.62),
                    fontsize=9.5, color="#5b6b7c", ha="center")
    mx_s, mn_s = sigma.mean(), mu.mean()
    ax.axvline(mx_s, color="#9aa8b7", ls="--", lw=1.2)
    ax.axhline(mn_s, color="#9aa8b7", ls="--", lw=1.2)
    ax.text(0.012, 0.985, "низкий риск, высокая доходность", transform=ax.transAxes,
            fontsize=9, color="#2f5c17", va="top", ha="left", style="italic")
    ax.text(0.988, 0.985, "высокий риск, высокая доходность", transform=ax.transAxes,
            fontsize=9, color="#7f6000", va="top", ha="right", style="italic")
    ax.text(0.012, 0.015, "низкий риск, низкая доходность", transform=ax.transAxes,
            fontsize=9, color="#5b6b7c", va="bottom", ha="left", style="italic")
    ax.text(0.988, 0.015, "высокий риск, низкая доходность", transform=ax.transAxes,
            fontsize=9, color="#8a1c1c", va="bottom", ha="right", style="italic")
    ax.set_xlabel("Риск: среднее квадратическое отклонение прибыли σᵢ, млн сом")
    ax.set_ylabel("Ожидаемая прибыль Bᵢ (критерий Байеса), млн сом")
    ax.set_title("Карта «риск — доходность» стратегий")
    ax.grid(alpha=0.25)
    ax.margins(x=0.14, y=0.34)
    save(fig, "fig8_risk_return.png")


if __name__ == "__main__":
    fig_matrix()
    fig_regret()
    fig_radar()
    fig_hurwicz()
    fig_bars()
    fig_stability()
    fig_scheme()
    fig_risk_return()
    print("Все иллюстрации построены:", OUT)
