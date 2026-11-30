from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

from agent.format_ru import q2


@dataclass(frozen=True)
class Savings:
    amount: float | None
    percent: float | None
    base: str
    base_amount: float | None
    avg_bf: float | None
    note: str


def trimmed_mean(prices: list[Decimal]) -> Decimal | None:
    """Среднее без одной минимальной и одной максимальной цены, если заявок не меньше трёх."""
    if not prices:
        return None
    ordered = sorted(prices)
    if len(ordered) >= 3:
        ordered = ordered[1:-1]
    return sum(ordered, Decimal("0")) / Decimal(len(ordered))


def mean(prices: list[Decimal]) -> Decimal | None:
    if not prices:
        return None
    return sum(prices, Decimal("0")) / Decimal(len(prices))


def deviation_pct(price: Decimal | None, reference: Decimal | None) -> float | None:
    if price is None or reference is None or reference == 0:
        return None
    return q2((price - reference) / reference * Decimal("100"))


def dumping_threshold(reference: Decimal | None) -> Decimal | None:
    if reference is None:
        return None
    return reference * Decimal("0.75")


def is_dumping(price: Decimal | None, reference: Decimal | None) -> bool | None:
    """Признак демпинга: цена на 25% и более ниже опорного среднего."""
    threshold = dumping_threshold(reference)
    if price is None or threshold is None:
        return None
    return price <= threshold


def procurement_savings(
    nmc: Decimal | None,
    bf_prices: list[Decimal],
    winner_price: Decimal | None,
) -> Savings:
    """Только закупочная экономия. Бюджетная не считается."""
    average = mean(bf_prices)
    avg_f = q2(average) if average is not None else None
    if winner_price is None:
        return Savings(
            None,
            None,
            "none",
            None,
            avg_f,
            "Цена победителя не определена, закупочная экономия не рассчитана.",
        )
    if not bf_prices:
        return Savings(
            None,
            None,
            "none",
            None,
            None,
            "Нет заявок, соответствующих блок-факторам. Закупочная экономия не рассчитана.",
        )
    if nmc is not None and nmc > 0:
        amount = nmc - winner_price
        percent = amount / nmc * Decimal("100")
        return Savings(
            q2(amount),
            q2(percent),
            "nmc",
            q2(nmc),
            avg_f,
            "Закупочная экономия = НМЦ − цена победителя. Бюджетная экономия не рассчитывается.",
        )
    assert average is not None
    amount = average - winner_price
    percent = amount / average * Decimal("100") if average else None
    return Savings(
        q2(amount),
        q2(percent) if percent is not None else None,
        "avg_bf",
        q2(average),
        avg_f,
        "НМЦ не установлена. Закупочная экономия = средняя цена заявок, соответствующих БФ, − цена победителя. "
        "Бюджетная экономия не рассчитывается.",
    )


def normalize_weights(weights: dict[str, Decimal]) -> dict[str, float]:
    cleaned = {key: value for key, value in weights.items() if value > 0}
    if not cleaned:
        return {"price": 100.0}
    if "price" not in cleaned and sum(cleaned.values(), Decimal("0")) < Decimal("100"):
        cleaned["price"] = Decimal("100") - sum(cleaned.values(), Decimal("0"))
    total = sum(cleaned.values(), Decimal("0"))
    if total <= 0:
        return {"price": 100.0}
    return {key: q2(value / total * Decimal("100")) or 0.0 for key, value in cleaned.items()}


def price_points(weight: float, price: Decimal, best: Decimal) -> float:
    if price <= 0 or best <= 0:
        return 0.0
    return q2(Decimal(str(weight)) * (best / price)) or 0.0


def ratio_points(weight: float, met: int, total: int) -> float | None:
    if total <= 0 or weight <= 0:
        return None
    return q2(Decimal(str(weight)) * (Decimal(met) / Decimal(total))) or 0.0
