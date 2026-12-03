"""Choose labeled endpoints and 5–7 evenly spaced ticks for linear axes."""

import math
from decimal import Decimal, ROUND_FLOOR


_STEPS = (1, 2, 2.5, 5, 1.5, 3, 4)


def tick_strings(ticks):
    # Use the shortest precision that faithfully distinguishes neighboring ticks.
    step = ticks[1] - ticks[0]
    extent = max(abs(ticks[0]), abs(ticks[-1]))
    if 1e-4 <= extent < 1e7:
        for decimals in range(16):
            labels = [format(t, f".{decimals}f") for t in ticks]
            if all(abs(float(s) - t) <= abs(step) * 1e-7 for s, t in zip(labels, ticks)):
                return [s.replace("-", "−") for s in labels]
    for precision in range(3, 18):
        labels = [format(t, f".{precision}g") for t in ticks]
        if len(set(labels)) == len(ticks) and all(
            abs(float(label) - t) <= abs(step) * 1e-7 for label, t in zip(labels, ticks)
        ):
            return [s.replace("-", "−") for s in labels]
    raise ValueError("The selected tick numbers need a different unit for display.")


def _decimal(value):
    number = float(value)
    if not math.isfinite(number):
        raise ValueError("Axis settings must be finite.")
    return Decimal(str(number))


def _same_endpoint(a, b):
    return abs(a - b) <= 2 * max(math.ulp(a), math.ulp(b))


def _clean_step_cost(step):
    scaled = float(step.scaleb(-step.adjusted()))
    return min(abs(math.log10(scaled / n)) + (0 if i < 4 else 0.025)
               for i, n in enumerate(_STEPS))


def _ticks_between(lo, hi, count):
    step = (hi - lo) / (count - 1)
    values = [float(lo + i * step) for i in range(count - 1)] + [float(hi)]
    if not all(math.isfinite(n) for n in values):
        return None
    if any(a >= b for a, b in zip(values, values[1:])):
        return None
    return values


def _check_supplied_ticks(ticks):
    decimal_ticks = [_decimal(n) for n in ticks]
    if not 5 <= len(decimal_ticks) <= 7:
        raise ValueError("Each axis needs 5–7 major tick values, including both endpoints.")
    step = (decimal_ticks[-1] - decimal_ticks[0]) / (len(decimal_ticks) - 1)
    if step <= 0:
        raise ValueError("Ticks must increase from the lower to the upper endpoint.")
    for a, b in zip(decimal_ticks, decimal_ticks[1:]):
        rounding = max(math.ulp(float(a)), math.ulp(float(b)))
        if b <= a or abs(b - a - step) > max(step * Decimal("1e-8"), _decimal(rounding) * 2):
            raise ValueError("Supply equally spaced increasing ticks for a linear axis.")
    return [float(n) for n in decimal_ticks]


def _fixed_ticks(limits):
    if len(limits) != 2:
        raise ValueError("limits must contain the lower and upper endpoint.")
    lo, hi = map(_decimal, limits)
    if lo >= hi:
        raise ValueError("The lower limit must be smaller than the upper limit.")
    choices = []
    for count in (6, 5, 7):
        values = _ticks_between(lo, hi, count)
        if values:
            step = (hi - lo) / (count - 1)
            choices.append((_clean_step_cost(step), values))
    if not choices:
        raise ValueError("The requested range cannot represent 5 distinct floating-point ticks.")
    return min(choices, key=lambda candidate: candidate[0])[1]


def _auto_ticks(low, high, body, mode):
    span = high - low
    # A constant series has no intrinsic scale. Use an order-of-magnitude
    # window around its level and still display its actual value.
    scale = span or (Decimal(10) ** (low.adjusted() - 1) if low else Decimal(1))
    best_score, best_ticks = None, None
    for exponent in range(scale.adjusted() - 2, scale.adjusted() + 2):
        for index, multiple in enumerate(_STEPS):
            step = Decimal(str(multiple)).scaleb(exponent)
            last_base = int((low / step).to_integral_value(rounding=ROUND_FLOOR))
            for count in (6, 5, 7):
                width = step * (count - 1)
                if width < span or (not span and width < scale / 4):
                    continue
                for base in range(last_base - count + 1, last_base + 1):
                    lo, hi = step * base, step * (base + count - 1)
                    if hi < high or lo > low:
                        continue
                    ticks = _ticks_between(lo, hi, count)
                    if ticks is None:
                        continue
                    margin = float(min(low - lo, hi - high) / width)
                    position = float((body - lo) / width)
                    if mode == "upper":
                        deficit = max(0, 2 / 3 - position)
                        # Prefer a little space around extrema while preserving
                        # readable vertical variation among feasible windows.
                        edge_cost = 0.15 * max(0, 1 - margin / 0.025)
                        location_cost = 0.08 * abs(position - 0.75)
                    else:
                        deficit, edge_cost = 0, 0
                        location_cost = 0.03 * abs(position - 0.5) if not span else 0
                    window_cost = abs(math.log10(float(width / scale)))
                    score = (round(deficit, 12), window_cost + edge_cost + location_cost
                             + (0 if index < 4 else 0.025), abs(6 - count))
                    if best_score is None or score < best_score:
                        best_score, best_ticks = score, ticks
    if best_ticks is None:
        raise ValueError("Could not represent this axis with 5–7 finite ticks. Rescale the units.")
    return best_ticks


def choose_axis(values, mode="x", limits=None, ticks=None, body=None):
    """Return ticks, limits, occupancy, body_height and notes for one axis.

    'upper' places a representative Y level in the top third by default.
    Pass body explicitly to use an independently computed representative level.
    Finite samples determine extent. User limits and ticks take precedence.
    """
    if mode not in ("x", "upper"):
        raise ValueError("mode must be 'x' or 'upper'.")
    samples = [float(n) for n in values if n is not None]
    samples = [n for n in samples if math.isfinite(n)]
    if not samples:
        raise ValueError("At least one finite sample is required.")
    low, high = _decimal(min(samples)), _decimal(max(samples))
    if mode == "upper" and body is None:
        samples.sort()
        mid = len(samples) // 2
        representative = (_decimal(samples[mid]) + _decimal(samples[(len(samples) - 1) // 2])) / 2
    else:
        representative = _decimal(body) if mode == "upper" else (low + high) / 2
    if representative < low or representative > high:
        raise ValueError("The representative level must lie inside the data range.")
    notes = []
    if ticks is not None:
        chosen = _check_supplied_ticks(ticks)
        if limits is not None:
            if len(limits) != 2 or not all(_same_endpoint(float(_decimal(n)), t)
                                           for n, t in zip(limits, (chosen[0], chosen[-1]))):
                raise ValueError("Supplied tick endpoints must agree with the requested limits.")
            chosen[0], chosen[-1] = map(float, limits)
    elif limits is not None:
        chosen = _fixed_ticks(limits)
    else:
        chosen = _auto_ticks(low, high, representative, mode)
    lo, hi = _decimal(chosen[0]), _decimal(chosen[-1])
    if low < lo or high > hi:
        lower_ok = low >= lo or _same_endpoint(float(low), float(lo))
        upper_ok = high <= hi or _same_endpoint(float(high), float(hi))
        if not (lower_ok and upper_ok):
            raise ValueError(f"Limits {chosen[0], chosen[-1]} exclude data {float(low), float(high)}.")
        notes.append("An endpoint differs from a sample only by floating-point roundoff.")
    position = float((representative - lo) / (hi - lo)) if mode == "upper" else None
    if position is not None and position < 2 / 3 - 1e-12:
        notes.append("The representative level is below the top third for this axis.")
    if high == low:
        notes.append("Constant data have zero span.")
    return {"limits": [chosen[0], chosen[-1]], "ticks": chosen,
            "occupancy": float((high - low) / (hi - lo)), "body_height": position, "notes": notes}
