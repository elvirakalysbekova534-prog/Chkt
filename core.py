# -*- coding: utf-8 -*-
"""
Расчётное ядро проектной работы
«Визуализация многокритериальных задач в условиях риска»

Автор: Али уулу Эшполот
Научный руководитель: Толобаева Кылымкан

Реализованы критерии принятия решений в условиях риска:
  - Вальда (максимин, крайний пессимизм)
  - Лапласа (максимум среднего, принцип недостаточного основания)
  - Байеса (максимум средневзвешенной ожидаемой полезности)
  - Сэвиджа (минимакс сожаления)
  - Гурвица (пессимизма-оптимизма) с коэффициентом склонности к риску alpha,
    а также обобщённый (расширенный) критерий Гурвица с вектором весов.

Обозначения:
  A = (a_ij)     матрица полезностей (выигрышей), i — стратегия, j — состояние среды
  P = (p_j)      вероятности состояний среды (для критерия Байеса)
  R = (r_ij)     матрица сожалений (рисков), r_ij = max_i a_ij - a_ij
  alpha ∈ [0,1]  коэффициент склонности к риску в критерии Гурвица:
                 alpha = 0 — крайний пессимизм (совпадает с Вальдом),
                 alpha = 1 — крайний оптимизм (совпадает с максимумом).
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Dict, List, Sequence

import numpy as np

CRITERIA_NAMES = {
    "wald": "Вальда (максимин)",
    "laplace": "Лапласа",
    "bayes": "Байеса",
    "savage": "Сэвиджа (минимакс сожаления)",
    "hurwicz": "Гурвица (пессимизма-оптимизма)",
}


# ----------------------------------------------------------------------------
# Вспомогательные преобразования
# ----------------------------------------------------------------------------
def as_matrix(a: Sequence[Sequence[float]]) -> np.ndarray:
    """Приводит матрицу полезностей к np.ndarray и проверяет её корректность."""
    m = np.asarray(a, dtype=float)
    if m.ndim != 2 or m.shape[0] < 2 or m.shape[1] < 2:
        raise ValueError("Матрица полезностей должна быть двумерной, размером не менее 2×2.")
    if np.isnan(m).any() or np.isinf(m).any():
        raise ValueError("Матрица полезностей содержит недопустимые значения (NaN/∞).")
    return m


def normalize_probs(p: Sequence[float], n_states: int) -> np.ndarray:
    """Проверяет и нормирует вектор вероятностей состояний среды."""
    probs = np.asarray(p, dtype=float).ravel()
    if probs.size != n_states:
        raise ValueError(f"Число вероятностей ({probs.size}) должно совпадать с числом состояний среды ({n_states}).")
    if (probs < 0).any():
        raise ValueError("Вероятности состояний среды не могут быть отрицательными.")
    s = probs.sum()
    if s <= 0:
        raise ValueError("Сумма вероятностей должна быть положительной.")
    return probs / s


def normalize_costs(c: Sequence[float]) -> np.ndarray:
    """Приводит вектор весов критериев к сумме 1."""
    w = np.asarray(c, dtype=float).ravel()
    if w.size != 5:
        raise ValueError("Вектор весов должен содержать 5 коэффициентов (по числу критериев).")
    if (w < 0).any():
        raise ValueError("Веса критериев не могут быть отрицательными.")
    s = w.sum()
    if s <= 0:
        raise ValueError("Сумма весов критериев должна быть положительной.")
    return w / s


# ----------------------------------------------------------------------------
# Отдельные критерии
# ----------------------------------------------------------------------------
def wald_scores(a: np.ndarray) -> np.ndarray:
    """Критерий Вальда: W_i = min_j a_ij (максимин, крайний пессимизм)."""
    return a.min(axis=1)


def laplace_scores(a: np.ndarray) -> np.ndarray:
    """Критерий Лапласа: L_i = (1/n) * sum_j a_ij (равновероятные состояния)."""
    return a.mean(axis=1)


def bayes_scores(a: np.ndarray, p: Sequence[float]) -> np.ndarray:
    """Критерий Байеса: B_i = sum_j p_j * a_ij (максимум ожидаемой полезности)."""
    p = normalize_probs(p, a.shape[1])
    return a @ p


def regret_matrix(a: np.ndarray) -> np.ndarray:
    """Матрица сожалений (рисков): r_ij = max_i a_ij - a_ij >= 0."""
    return a.max(axis=0)[None, :] - a


def savage_scores(a: np.ndarray) -> np.ndarray:
    """Критерий Сэвиджа: S_i = max_j r_ij (минимизируется — минимакс сожаления)."""
    return regret_matrix(a).max(axis=1)


def hurwicz_scores(a: np.ndarray, alpha: float) -> np.ndarray:
    """Критерий Гурвица: H_i = alpha * max_j a_ij + (1 - alpha) * min_j a_ij,
    где alpha — коэффициент склонности к риску (0 — пессимизм, 1 — оптимизм)."""
    if not 0.0 <= alpha <= 1.0:
        raise ValueError("Коэффициент склонности к риску alpha должен принадлежать отрезку [0; 1].")
    return alpha * a.max(axis=1) + (1.0 - alpha) * a.min(axis=1)


def generalized_hurwicz_scores(a: np.ndarray, weights: Sequence[float]) -> np.ndarray:
    """Обобщённый критерий Гурвица: H_i = sum_j w_j * a_i,(j),
    где веса w_j >= 0, sum w_j = 1, назначены упорядоченным по возрастанию
    значениям строки a_i (позиционный критерий)."""
    w = np.asarray(weights, dtype=float).ravel()
    if w.size != a.shape[1]:
        raise ValueError("Число весов обобщённого критерия Гурвица должно равняться числу состояний среды.")
    if (w < 0).any():
        raise ValueError("Веса обобщённого критерия Гурвица не могут быть отрицательными.")
    w = w / w.sum()
    srt = np.sort(a, axis=1)  # по возрастанию: худшее ... лучшее
    return srt @ w


# ----------------------------------------------------------------------------
# Полное решение задачи
# ----------------------------------------------------------------------------
@dataclass
class DecisionResult:
    matrix: np.ndarray
    probs: np.ndarray
    regret: np.ndarray
    alpha: float
    weights: np.ndarray
    scores: Dict[str, np.ndarray]                 # оценки стратегий по критериям
    best: Dict[str, List[int]]                    # лучшие стратегии (индексы)
    wald_val: float                               # цена (значение) критерия Вальда
    savage_val: float                             # минимаксное сожаление
    normalized: Dict[str, np.ndarray] = field(default_factory=dict)  # нормированные оценки 0..1
    weighted: np.ndarray | None = None            # взвешенная оценка (компромисс)
    best_weighted: List[int] | None = None
    alpha_star: float | None = None               # критическое alpha смены решения
    alpha_star_pair: tuple | None = None          # (стратегия А, стратегия Б)
    stability: Dict[str, float] = field(default_factory=dict)  # устойчивость решений Байеса/Лапласа
    notes: List[str] = field(default_factory=list)


def _argbest(vals: np.ndarray, maximize: bool = True, tol: float = 1e-9) -> List[int]:
    v = vals if maximize else -vals
    m = v.max()
    return [int(i) for i in np.where(np.abs(v - m) <= tol * max(1.0, abs(m)))[0]]


def _minmax_normalize(a: np.ndarray) -> np.ndarray:
    """Нормировка «min-max» по столбцам: (a - min)/(max - min) → [0; 1]."""
    lo = a.min(axis=0)
    hi = a.max(axis=0)
    rng = np.where(hi - lo > 1e-12, hi - lo, 1.0)
    return (a - lo) / rng


def critical_alpha(a: np.ndarray) -> tuple:
    """Критическое значение alpha*, при котором по критерию Гурвица меняется
    оптимальная стратегия: H_А(alpha) = H_Б(alpha).

    Возвращает (alpha*, i, j) — ближайшую к 0.5 точку смены лидера (или None)."""
    mn = a.min(axis=1)
    mx = a.max(axis=1)
    n = len(mn)
    found = []
    for i in range(n):
        for j in range(i + 1, n):
            d = (mx[i] - mn[i]) - (mx[j] - mn[j])
            if abs(d) < 1e-12:
                continue
            alpha = (mn[j] - mn[i]) / d  # H_i(alpha) = H_j(alpha)
            if 0.0 < alpha < 1.0:
                h_val = mn[i] + alpha * (mx[i] - mn[i])
                # точка должна быть «актуальной»: выше остальных стратегий
                if all(h_val + 1e-9 >= mn[k] + alpha * (mx[k] - mn[k]) for k in range(n)):
                    found.append((alpha, i, j))
    if not found:
        return None
    found.sort(key=lambda t: abs(t[0] - 0.5))
    alpha, i, j = found[0]
    return (round(float(alpha), 4), int(i), int(j))


def stability_bayes(a: np.ndarray, p: Sequence[float], switch_to: int,
                    state_index: int = 0) -> float:
    """Минимальное новое значение вероятности состояния state_index (j = 0),
    при котором оптимальная по Байесу стратегия уступает место стратегии switch_to.

    Остальные вероятности перераспределяются ПРОПОРЦИОНАЛЬНО, чтобы их сумма
    оставалась равной 1 - p_new:
        p_j(x) = p_j * (1 - x) / (1 - p_0),  j > 0.

    Так как B_i(x) = a_i0 * x + K_i * (1 - x) / (1 - p_0) — линейная функция x,
    точка безразличия находится аналитически:
        x* = D / (D + a_switch,0 - a_best,0),  D = (K_best - K_switch) / (1 - p_0).
    Возвращает x* (или +inf, если смена лидера при росте вероятности невозможна)."""
    p = normalize_probs(p, a.shape[1])
    b = a @ p
    best = int(np.argmax(b))
    if best == switch_to:
        return float("inf")
    p0 = p[state_index]
    if p0 >= 1 - 1e-12:
        return float("inf")
    K = lambda i: float(sum(a[i, j] * p[j] for j in range(a.shape[1]) if j != state_index))
    D = (K(best) - K(switch_to)) / (1.0 - p0)
    d0 = a[switch_to, state_index] - a[best, state_index]
    if abs(D + d0) < 1e-12:
        return float("inf")
    x = D / (D + d0)
    if x <= p0 + 1e-12:
        return float("inf")
    return float(min(x, 1.0))


def solve(a: Sequence[Sequence[float]], probs: Sequence[float] | None = None,
          alpha: float = 0.5, weights: Sequence[float] | None = None,
          criteria_costs: Sequence[float] | None = None) -> DecisionResult:
    """Полное решение многокритериальной задачи в условиях риска.

    Параметры:
      a              — матрица полезностей (m стратегий × n состояний среды);
      probs          — вероятности состояний среды (если None — равновероятны);
      alpha          — коэффициент склонности к риску для критерия Гурвица;
      weights        — веса для обобщённого критерия Гурвица (если None — не считается);
      criteria_costs — веса (коэффициенты относительной важности) критериев для
                       взвешенного компромиссного решения (Вальд, Лаплас, Байес,
                       Сэвидж, Гурвиц); если None — равные веса.
    """
    a = as_matrix(a)
    m, n = a.shape
    if probs is None:
        probs = np.full(n, 1.0 / n)
    p = normalize_probs(probs, n)

    r = regret_matrix(a)
    scores: Dict[str, np.ndarray] = {
        "wald": wald_scores(a),
        "laplace": laplace_scores(a),
        "bayes": bayes_scores(a, p),
        "savage": savage_scores(a),
        "hurwicz": hurwicz_scores(a, alpha),
    }
    if weights is not None:
        scores["hurwicz_gen"] = generalized_hurwicz_scores(a, weights)

    best = {
        "wald": _argbest(scores["wald"], True),
        "laplace": _argbest(scores["laplace"], True),
        "bayes": _argbest(scores["bayes"], True),
        "savage": _argbest(scores["savage"], False),   # минимизируется
        "hurwicz": _argbest(scores["hurwicz"], True),
    }
    if "hurwicz_gen" in scores:
        best["hurwicz_gen"] = _argbest(scores["hurwicz_gen"], True)

    res = DecisionResult(
        matrix=a, probs=p, regret=r, alpha=float(alpha),
        weights=np.asarray(weights, dtype=float).ravel() if weights is not None else np.array([]),
        scores=scores, best=best,
        wald_val=float(scores["wald"].max()),
        savage_val=float(scores["savage"].min()),
    )

    # ---- Нормированные оценки (0..1): все критерии приводятся к виду «чем больше, тем лучше»
    norm: Dict[str, np.ndarray] = {}
    for key in ("wald", "laplace", "bayes", "hurwicz", "hurwicz_gen"):
        if key in scores:
            norm[key] = _minmax_normalize(scores[key][:, None])[:, 0]
    # Для Сэвиджа «чем меньше, тем лучше» → инвертируем
    sv = scores["savage"]
    lo, hi = sv.min(), sv.max()
    norm["savage"] = (hi - sv) / (hi - lo) if hi - lo > 1e-12 else np.ones(m)
    res.normalized = norm

    # ---- Взвешенное (компромиссное) решение по совокупности критериев
    keys5 = ["wald", "laplace", "bayes", "savage", "hurwicz"]
    cc = normalize_costs(criteria_costs if criteria_costs is not None else [1, 1, 1, 1, 1])
    comp = np.zeros(m)
    for w, k in zip(cc, keys5):
        comp += w * norm[k]
    res.weighted = comp
    res.best_weighted = _argbest(comp, True)

    # ---- Критическое значение alpha для критерия Гурвица
    res.alpha_star_pair = critical_alpha(a)
    res.alpha_star = res.alpha_star_pair[0] if res.alpha_star_pair else None

    # ---- Устойчивость решения по Байесу: насколько может вырасти вероятность S1,
    #      чтобы лидер сменился (остальные вероятности перераспределяются пропорционально)
    best_b = best["bayes"][0]
    worst_x, worst_alt = float("inf"), None
    for i in range(m):
        if i == best_b:
            continue
        x = stability_bayes(a, p, i, 0)
        if x < worst_x:
            worst_x, worst_alt = x, i
    if worst_alt is not None and math.isfinite(worst_x):
        res.stability["bayes_p1_crit"] = float(worst_x)
        res.stability["bayes_gap"] = float(worst_x - p[0])
        res.stability["bayes_rival"] = float(worst_alt)

    # Байесовское решение при равновероятных состояниях (совпадает с Лапласом)
    res.notes.append(
        "Критерий Лапласа эквивалентен критерию Байеса при равновероятных состояниях среды."
    )
    if abs(alpha) < 1e-12:
        res.notes.append("При alpha = 0 критерий Гурвица вырождается в критерий Вальда.")
    if abs(alpha - 1.0) < 1e-12:
        res.notes.append("При alpha = 1 критерий Гурвица вырождается в критерий крайнего оптимизма.")
    return res


# ----------------------------------------------------------------------------
# Контрольный (тестовый) пример для проверки реализации
# ----------------------------------------------------------------------------
def _self_test() -> None:
    # Классическая матрица 3×3: A1(20, 10, -5), A2(25, 15, -10), A3(5, 8, 12)
    A = [[20, 10, -5], [25, 15, -10], [5, 8, 12]]
    p = [0.5, 0.3, 0.2]
    alpha = 0.6
    res = solve(A, p, alpha)

    assert np.allclose(res.scores["wald"], [-5, -10, 5])
    assert np.allclose(res.scores["laplace"], [25 / 3, 10, 25 / 3])
    assert np.allclose(res.regret, [[5, 5, 17], [0, 0, 22], [20, 7, 0]])
    assert np.allclose(res.scores["savage"], [17, 22, 20])

    B = np.array([12.0, 15.0, 7.3])
    H = np.array([10.0, 11.0, 9.2])
    assert np.allclose(res.scores["bayes"], B)
    assert np.allclose(res.scores["hurwicz"], H)
    assert res.best["wald"] == [2]      # A3 (5 > -5 > -10)
    assert res.best["laplace"] == [1]   # A2 (10.0)
    assert res.best["bayes"] == [1]     # A2 (15.0)
    assert res.best["savage"] == [0]    # A1 (min сожаления = 17)
    assert res.best["hurwicz"] == [1]   # A2 (11.0)
    print("Контрольный пример пройден: все критерии рассчитаны верно.")


if __name__ == "__main__":
    _self_test()
