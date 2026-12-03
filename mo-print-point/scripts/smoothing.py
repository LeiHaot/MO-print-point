"""Resolve the current request's smoothing choice before opening Origin."""

import math


MENU = """1. 不平滑
2. 平滑（Codex 决定）
3. 平滑自定义
4. 平滑 5 点
5. 平滑 7 点"""


class SmoothingChoiceRequired(ValueError):
    """The caller must get the user's current choice before plotting."""


def finite_runs(values):
    """Yield half-open index ranges; every missing value interrupts a window."""
    start = None
    for i, value in enumerate(values):
        if value is None or not math.isfinite(value):
            if start is not None:
                yield start, i
                start = None
        elif start is None:
            start = i
    if start is not None:
        yield start, len(values)


def _segments(panels):
    for n, panel in enumerate(panels, 1):
        for series in panel["series"]:
            spans = list(finite_runs(series["y"]))
            if not spans:
                raise ValueError(f"第 {n} 幅的 {series['name']} 没有有效数据。")
            for first, stop in spans:
                yield n, series, first, stop


def _check_window(window, segments):
    if type(window) is not int or window < 5 or window % 2 == 0:
        raise ValueError("二阶居中 SG 平滑需要至少 5 点的奇数整数窗口，例如 5、7、11、15 或 21。")
    for n, series, first, stop in segments:
        if stop - first < window:
            raise ValueError(
                f"第 {n} 幅的 {series['name']} 在第 {first + 1}–{stop} 个采样点间"
                f"只有 {stop - first} 个连续有效值，无法应用 {window} 点窗口。"
            )


def _automatic(segments, purpose):
    """Screen candidate widths on sample indices. Origin computes the final Y."""
    import numpy as np

    if purpose not in ("peaks", "overview"):
        raise ValueError("自动选择的 purpose 可填 peaks（关注峰位峰高）或 overview（关注整体谱形）。")
    shortest = min(stop - first for _, _, first, stop in segments)
    # Express widths in samples, since sampling intervals can vary across the spectrum.
    candidates = [n for n in (5, 7, 11, 15, 21) if n <= shortest]
    signals = []
    noise_ratio = 0.0
    for _, series, first, stop in segments:
        y = np.asarray(series["y"][first:stop], dtype=float)
        if y.max() == y.min():
            continue
        # Scale before subtraction to handle very large and very small signals.
        y = y / np.max(np.abs(y))
        y = (y - y.min()) / np.ptp(y)
        d2 = np.diff(y, n=2)
        # For independent point noise, its second difference has sqrt(6) times the SD.
        q25, q75 = np.percentile(d2, (25, 75))
        noise = (q75 - q25) / (1.349 * math.sqrt(6))
        signals.append((y, noise))
        noise_ratio = max(noise_ratio, float(noise))

    goal = "峰位和峰高" if purpose == "peaks" else "整体谱形"
    if noise_ratio < .003:
        return 5, (f"关注{goal}。各段二阶差分估计的相对噪声最高为 {noise_ratio:.2%}，"
                   "使用 5 点保留局部细节。")

    height_limit, shift_limit = (.02, 1) if purpose == "peaks" else (.06, 3)
    # Choose the largest screened width respecting extrema on every plotted signal.
    # A flat or noisy peak has no unique location. Locate the nearest raw
    # sample within one estimated noise SD of the raw maximum or minimum.
    for window in reversed(candidates):
        half = window // 2
        offsets = np.arange(-half, half + 1, dtype=float)
        weights = np.linalg.pinv(np.vander(offsets, 3, increasing=True))[0]
        change = 0.0
        local_change = 0.0
        shift = 0
        for signal, noise in signals:
            # Origin's Reflect includes the edge sample, as in NumPy's symmetric padding.
            trial = np.convolve(np.pad(signal, half, mode="symmetric"), weights, mode="valid")
            # Include smaller features that never reach the global extrema.
            local_change = max(local_change, float(np.max(np.abs(signal - trial))) - 2 * noise)
            for raw_extreme, idx in ((0.0, int(np.argmin(trial))), (1.0, int(np.argmax(trial)))):
                change = max(change, abs(trial[idx] - raw_extreme))
                positions = np.flatnonzero(np.abs(signal - raw_extreme) <= noise)
                shift = max(shift, int(np.min(np.abs(positions - idx))))
        if max(change, local_change) <= height_limit and shift <= shift_limit:
            return window, (f"关注{goal}，相对噪声估计最高 {noise_ratio:.2%}。候选窗口中，"
                            f"{window} 点试算的各段全局峰谷高度最大变化为段内幅度的 {change:.2%}，"
                            f"试算极值距原始极值噪声带内的最近采样点最多 {shift} 点。")
    return 5, (f"关注{goal}。相对噪声估计最高 {noise_ratio:.2%}，试算窗口均超过"
               f"{height_limit:.0%} 段内幅度或 {shift_limit} 点的变化限值，选最小 5 点。"
               "判读峰位、峰高时请核对原始列。")


def resolve_smoothing(config, panels):
    """Return the method, window and justification without modifying any panel."""
    choice = config.get("smoothing")
    if config.get("kind", "spectrum") not in ("spectrum", "line"):
        raise ValueError("kind 应为 spectrum 或 line。")
    if choice is None:
        if config.get("kind") == "line":
            choice = {"mode": "none"}
        else:
            raise SmoothingChoiceRequired("本次光谱采用哪种平滑方式？\n" + MENU)
    if not isinstance(choice, dict):
        raise ValueError("smoothing 应为带 mode 的对象。")
    mode = choice.get("mode")
    if mode is None:
        raise SmoothingChoiceRequired("本次光谱采用哪种平滑方式？\n" + MENU)
    if mode not in ("none", "auto", "custom", "5", "7"):
        raise ValueError("未知的 smoothing.mode。\n" + MENU)

    window = choice.get("window")
    if mode == "none":
        if window is not None:
            raise ValueError("不平滑的配方不能同时指定窗口点数。")
        return dict(mode=mode, window=None, method="none", order=None, boundary=None,
                    reason="按原始采样值绘图。")
    segments = list(_segments(panels))
    if not segments:
        raise ValueError("平滑需要至少一个有数据的系列。")
    if mode in ("5", "7"):
        if window is not None and (type(window) is not int or window != int(mode)):
            raise ValueError(f"预设 {mode} 点与配方中的 window 不一致。")
        window, reason = int(mode), f"按本次指定的 {mode} 点预设执行。"
    elif mode == "custom":
        if window is None:
            raise SmoothingChoiceRequired("自定义平滑窗口用多少个采样点？例如 11、15 或 21。")
        reason = "按本次自定义窗口执行。"
    else:
        reason = choice.get("reason")
        if window is None and reason is None:
            _check_window(5, segments)
            window, reason = _automatic(segments, choice.get("purpose", config.get("purpose", "peaks")))
        elif window is None or not isinstance(reason, str) or not reason.strip():
            raise ValueError("Codex 自选窗口时须在配方中同时写入 window 和基于数据、用途的 reason。")
        reason = reason.strip()
    _check_window(window, segments)
    return dict(mode=mode, window=window, method="Savitzky-Golay", order=2,
                boundary="reflect", reason=reason)
