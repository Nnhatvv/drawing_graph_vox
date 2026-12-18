import os
import re
import tempfile
from types import SimpleNamespace

import gradio as gr
import numpy as np
import pandas as pd
import matplotlib as mpl
import matplotlib.pyplot as plt
from matplotlib.ticker import MultipleLocator
from scipy.signal import savgol_filter

from generator import draw_ex


def parse_sta_txt_to_df(filepath: str):
    """Đọc file Raw Data (.txt / .mdsc) của máy STA/DSC."""
    with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
        lines = f.readlines()

    sample_name = os.path.splitext(os.path.basename(filepath))[0]
    sample_mass = 1.0
    current_seg = 0
    rows = []
    data_pattern = re.compile(
        r"^\s*(\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s+([-+]?\d*\.?\d+)\s*$"
    )

    for line in lines:
        m_sn = re.search(r"//Sample Name\s*:\s*(.+)", line)
        if m_sn:
            sample_name = m_sn.group(1).strip()
        m_sm = re.search(r"//Sample Mass\s*:\s*([\d.]+)", line)
        if m_sm:
            sample_mass = float(m_sm.group(1))
        m_seg = re.search(r"//Segment\s+(\d+)\s*:", line)
        if m_seg:
            current_seg = int(m_seg.group(1))
            continue
        m_d = data_pattern.match(line)
        if m_d:
            rows.append((current_seg, float(m_d.group(2)), float(m_d.group(3)), float(m_d.group(4))))

    df = pd.DataFrame(rows, columns=["Segment", "Time_min", "Temperature", "DSC_mW"])
    return df, sample_name, sample_mass


def auto_find_integration_bounds(t_arr, dsc_arr, mode="endo"):
    """Detect a peak's two baseline shoulders on a uniform temperature grid.

    Detection alone uses the smoothed, temperature-sorted signal. Integration
    still uses the original time-ordered measurements, including repeated
    temperatures. Raise rather than manufacture bounds if either shoulder
    cannot be identified.
    """
    if mode not in ("endo", "exo"):
        raise ValueError("Loại peak không hợp lệ.")
    t = np.asarray(t_arr, dtype=float)
    y = np.asarray(dsc_arr, dtype=float)
    valid = np.isfinite(t) & np.isfinite(y)
    grouped = pd.DataFrame({"temp": t[valid], "signal": y[valid]}).groupby("temp")["signal"].median()
    if len(grouped) < 20:
        raise ValueError("Không đủ nhiệt độ phân biệt để tự xác định vùng tích phân.")
    x = grouped.index.to_numpy()
    span = x[-1] - x[0]
    # Equal temperature spacing prevents repeated samples from dominating the
    # fit; cap the grid size and scale smoothing to temperature, not row count.
    n = min(5001, 4 * len(x), max(41, int(span / 0.05) + 1))
    grid = np.linspace(x[0], x[-1], n)
    step = grid[1] - grid[0]
    signal = np.interp(grid, x, grouped.to_numpy()) * (1 if mode == "exo" else -1)
    window = min(n if n % 2 else n - 1, max(5, 2 * int(0.45 / step / 2) + 1))
    smooth = savgol_filter(signal, window, 2)

    # Robust representative points away from the ends (initial/final ramp
    # transients). A sloped baseline is allowed.
    fraction = np.linspace(0, 1, n)
    left = (fraction >= 0.05) & (fraction <= 0.15)
    right = (fraction >= 0.85) & (fraction <= 0.95)
    xl, xr = np.median(grid[left]), np.median(grid[right])
    yl, yr = np.median(smooth[left]), np.median(smooth[right])
    baseline = yl + (yr - yl) * (grid - xl) / (xr - xl)
    residual = smooth - baseline
    peak = int(np.argmax(residual))
    height = float(residual[peak])
    raw_noise = np.diff(signal)
    noise = 1.4826 * np.median(np.abs(raw_noise - np.median(raw_noise))) / np.sqrt(2)
    if height <= max(8 * noise, np.finfo(float).eps * max(1, np.max(np.abs(signal))) * 100):
        raise ValueError("Không phát hiện peak nổi bật so với nhiễu/baseline.")

    # Refine each shoulder independently: the two sides can have different
    # steady heat flows (or baseline slopes). First locate low-amplitude,
    # locally stable windows near the dominant peak, then fit their medians.
    stable = max(3, int(np.ceil(min(0.6, 0.025 * span) / step)))
    def scan(direction, values, tolerance, max_variation=None):
        for j in range(peak + direction, -1 if direction < 0 else n, direction):
            end = j + direction * (stable - 1)
            if not 0 <= end < n:
                break
            indices = np.arange(j, end + direction, direction)
            if np.all(np.abs(values[indices]) <= tolerance):
                if max_variation is None or np.ptp(smooth[indices]) <= max_variation:
                    return end, indices
        return None, None

    _, left_shoulder = scan(-1, residual, 0.06 * height, 0.012 * height)
    _, right_shoulder = scan(1, residual, 0.06 * height, 0.012 * height)
    local_bounds = None
    if left_shoulder is not None and right_shoulder is not None:
        # Move farther into the shoulders before fitting, so the low-amplitude
        # tail of the transition does not bias the baseline toward the peak.
        margin = max(stable, int(np.ceil(min(1.0, 0.04 * span) / step)))
        if left_shoulder.min() >= margin and right_shoulder.max() + margin < n:
            outer_left, outer_right = left_shoulder - margin, right_shoulder + margin
            if np.ptp(smooth[outer_left]) <= 0.012 * height and np.ptp(smooth[outer_right]) <= 0.012 * height:
                left_shoulder, right_shoulder = outer_left, outer_right
        local_bounds = (int(left_shoulder.min()), int(right_shoulder.max()))
        xl, xr = np.median(grid[left_shoulder]), np.median(grid[right_shoulder])
        yl, yr = np.median(smooth[left_shoulder]), np.median(smooth[right_shoulder])
        refined = yl + (yr - yl) * (grid - xl) / (xr - xl)
        # A local baseline can be offset from the global baseline.
        residual = smooth - refined
        height = float(residual[peak])

    # Require a sustained return to the baseline, not just a flat point
    # (the apex and shoulders of a multi-lobed peak may also have zero slope).
    tolerance = max(0.01 * height, 4 * noise)
    if height <= 0 or tolerance >= 0.2 * height:
        raise ValueError("Tín hiệu nhiễu quá lớn để xác định giới hạn tin cậy.")
    def find_shoulder(direction):
        outer, _ = scan(direction, residual, tolerance, max(0.012 * height, 4 * noise))
        return outer

    lo, hi = find_shoulder(-1), find_shoulder(1)
    if lo is None or hi is None:
        if local_bounds is None:
            raise ValueError("Không tìm được baseline ổn định ở cả hai phía peak.")
        # The shoulders may be curved (e.g., crystallization with recalescence).
        # Use the independently located local windows if the line fit cannot
        # satisfy the stricter threshold on both sides.
        lo, hi = local_bounds
    if local_bounds is not None:
        lo, hi = min(lo, local_bounds[0]), max(hi, local_bounds[1])
    # Report actual observed temperatures, outward from the detected shoulders.
    lower = x[max(0, np.searchsorted(x, grid[lo], side="right") - 1)]
    upper = x[min(len(x) - 1, np.searchsorted(x, grid[hi], side="left"))]
    if not lower < grid[peak] < upper:
        raise ValueError("Khoảng tích phân tự động không hợp lệ.")
    return float(lower), float(upper)


def resolve_dsc_peak(seg_df, lower, upper, mode, mass_mg):
    """Resolve bounds and return a peak analysis, failing explicitly if invalid."""
    phase = "Endo" if mode == "endo" else "Exo"
    automatic = lower == 0 and upper == 0
    try:
        if automatic:
            lower, upper = auto_find_integration_bounds(
                seg_df["Temperature"].values, seg_df["DSC_mW"].values, mode=mode)
        elif not (np.isfinite(float(lower)) and np.isfinite(float(upper)) and lower < upper):
            raise ValueError("Min phải nhỏ hơn Max, hoặc cả hai bằng 0 để tự động.")
        result = analyze_dsc_peak(seg_df, (lower, upper), mode=mode, mass_mg=mass_mg)
        if result is None:
            raise ValueError("Khoảng tích phân không đủ dữ liệu hợp lệ.")
        return result, (lower, upper), automatic
    except (ValueError, TypeError) as exc:
        raise gr.Error(f"{phase}: {exc} Vui lòng kiểm tra và nhập Temp Min/Max thủ công.") from exc


def analyze_dsc_peak(seg_df: pd.DataFrame, t_range: tuple, mode: str = "exo", mass_mg: float = 1.0):
    """Tính Integration (mJ), Enthalpy (J/g), Peak Value, Origin Point và End Point."""
    t_min, t_max = min(t_range), max(t_range)
    sub = seg_df[(seg_df["Temperature"] >= t_min) & (seg_df["Temperature"] <= t_max)].copy().reset_index(drop=True)
    if len(sub) < 5:
        return None

    t_sec = sub["Time_min"].values * 60.0
    if not np.isfinite(t_sec).all() or np.any(np.diff(t_sec) <= 0):
        raise ValueError("Thời gian đo trong vùng tích phân phải hữu hạn và tăng liên tục.")
    temp = sub["Temperature"].values
    dsc = sub["DSC_mW"].values

    baseline = dsc[0] + (dsc[-1] - dsc[0]) * (t_sec - t_sec[0]) / (t_sec[-1] - t_sec[0])
    diff = dsc - baseline

    peak_idx = int(np.argmax(diff)) if mode == "exo" else int(np.argmin(diff))
    integration_mj = float(np.trapezoid(np.abs(diff), t_sec)) if hasattr(np, "trapezoid") else float(np.trapz(np.abs(diff), t_sec))
    enthalpy_jg = integration_mj / mass_mg if mass_mg > 0 else 0.0

    def find_tangent_intersect(time_arr, t_arr, y_arr, b_arr):
        n = len(y_arr)
        if n < 5:
            return float(t_arr[0]), float(b_arr[0]), float(t_arr[0]), float(y_arr[0])

        win = min(7, n if n % 2 == 1 else n - 1)
        y_smooth = pd.Series(y_arr).rolling(window=win, center=True, min_periods=1).mean().values

        grad_time = np.gradient(y_smooth, time_arr)
        idx = int(np.argmax(np.abs(grad_time)))

        i1 = max(0, idx - 4)
        i2 = min(n, idx + 5)
        time_win = time_arr[i1:i2]
        y_win = y_smooth[i1:i2]

        if np.ptp(time_win) > 1e-6 and len(time_win) >= 2:
            slope, intercept = np.polyfit(time_win, y_win, 1)
            if abs(time_arr[-1] - time_arr[0]) > 1e-6:
                b_slope = (b_arr[-1] - b_arr[0]) / (time_arr[-1] - time_arr[0])
                b_intercept = b_arr[0] - b_slope * time_arr[0]
            else:
                b_slope = 0.0
                b_intercept = float(b_arr[idx])

            if abs(slope - b_slope) > 1e-6:
                time_intersect = (b_intercept - intercept) / (slope - b_slope)
                y_intersect = slope * time_intersect + intercept
                temp_intersect = float(np.interp(time_intersect, time_arr, t_arr))
                return temp_intersect, float(y_intersect), float(t_arr[idx]), float(y_smooth[idx])

        return float(t_arr[0]), float(b_arr[0]), float(t_arr[0]), float(y_arr[0])

    onset_temp, onset_y, tan1_t, tan1_y = find_tangent_intersect(
        t_sec[:peak_idx + 1], temp[:peak_idx + 1], dsc[:peak_idx + 1], baseline[:peak_idx + 1]
    )
    endset_temp, endset_y, tan2_t, tan2_y = find_tangent_intersect(
        t_sec[peak_idx:], temp[peak_idx:], dsc[peak_idx:], baseline[peak_idx:]
    )

    return {
        "sub": sub,
        "baseline": baseline,
        "peak_temp": float(temp[peak_idx]),
        "peak_dsc": float(dsc[peak_idx]),
        "onset_temp": onset_temp,
        "onset_y": onset_y,
        "tan1": (tan1_t, tan1_y),
        "endset_temp": endset_temp,
        "endset_y": endset_y,
        "tan2": (tan2_t, tan2_y),
        "integration_mj": integration_mj,
        "enthalpy_jg": enthalpy_jg,
    }


def normalize_dsc_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Chuẩn hóa tên cột Temperature, DSC_mW, Time_min."""
    df = df.copy()
    col_map = {}
    for c in df.columns:
        cl = str(c).strip().lower()
        if cl == "segment":
            col_map[c] = "Segment"
        elif cl in ("temperature", "temp", "temp/°c", "temp_c", "nhiệt độ") or cl.startswith("temp"):
            if "Temperature" not in col_map.values():
                col_map[c] = "Temperature"
        elif cl in ("dsc_mw", "dsc", "dsc/mw", "dsc (mw)") or cl.startswith("dsc"):
            if "DSC_mW" not in col_map.values():
                col_map[c] = "DSC_mW"
        elif cl in ("time_min", "time/min", "time", "phút"):
            if "Time_min" not in col_map.values():
                col_map[c] = "Time_min"

    df = df.rename(columns=col_map)
    if "Temperature" not in df.columns or "DSC_mW" not in df.columns:
        raise gr.Error(f"File thiếu cột Nhiệt độ hoặc DSC. Cột hiện có: {list(df.columns)}")

    if "Time_min" not in df.columns:
        df["Time_min"] = np.arange(len(df)) * (0.3 / 60.0)

    df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
    df["DSC_mW"] = pd.to_numeric(df["DSC_mW"], errors="coerce")
    df["Time_min"] = pd.to_numeric(df["Time_min"], errors="coerce")
    df = df.dropna(subset=["Temperature", "DSC_mW"]).reset_index(drop=True)
    if df.empty:
        raise gr.Error("Không có dữ liệu DSC hợp lệ.")
    if "Segment" in df.columns:
        seg = pd.to_numeric(df["Segment"], errors="coerce")
        if not np.isfinite(seg).all() or (seg < 0).any() or (seg % 1 != 0).any():
            raise gr.Error("Cột Segment phải chứa số nguyên không âm.")
        df["Segment"] = seg.astype(int)
    return df


ALL_DATA = "all"
NO_PEAK = "none"


def read_dsc_file(file):
    path = os.fspath(file) if isinstance(file, (str, os.PathLike)) else os.fspath(file.name)
    stub = os.path.splitext(os.path.basename(path))[0]
    if path.lower().endswith((".txt", ".mdsc")):
        df, name, mass = parse_sta_txt_to_df(path)
    else:
        df, name, mass = pd.read_excel(path), stub, 1.0
    return normalize_dsc_columns(df), stub, name, mass


def segment_keys(df):
    if "Segment" not in df.columns:
        return [ALL_DATA]
    return [str(i) for i in sorted(df["Segment"].unique())]


def segment_label(key):
    return "All data (không có cột Segment)" if key == ALL_DATA else f"Segment {key}"


def segment_data(df, key):
    if key == ALL_DATA and "Segment" not in df.columns:
        return df
    if "Segment" in df.columns and key in segment_keys(df):
        return df[df["Segment"] == int(key)]
    raise gr.Error(f"Không tìm thấy {segment_label(key)} trong file.")


def choices_for_segments(keys):
    return [(segment_label(key), key) for key in keys]


def peak_choices(keys):
    return [("Không phân tích đỉnh", NO_PEAK), *choices_for_segments(keys)]


def discover_dsc_segments(files):
    """List common segments; never guess which segment represents a physical phase."""
    files = files if isinstance(files, list) else ([files] if files else [])
    if not files:
        return [], "Tải file để tự động nhận diện segment."
    common = None
    summaries = []
    for file in files:
        df, stub, _, mass = read_dsc_file(file)
        keys = segment_keys(df)
        common = keys if common is None else [k for k in common if k in keys]
        descriptions = []
        for key in keys:
            part = segment_data(df, key)
            descriptions.append(f"{segment_label(key)}: {len(part):,} mẫu, "
                                f"{part.Temperature.min():.2f} đến {part.Temperature.max():.2f} °C")
        summaries.append(f"{stub} ({mass:g} mg): " + "; ".join(descriptions))
    if not common:
        summaries.append("Không có segment chung. Hãy tải các file có segment tương thích hoặc vẽ từng file.")
    return common, "\n".join(summaries)


def validate_segment_selection(df, selected, exo, endo):
    keys = segment_keys(df)
    if not selected:
        raise gr.Error("Vui lòng chọn ít nhất một segment để vẽ.")
    if any(key not in keys for key in selected):
        raise gr.Error("Segment đã chọn không có trong tất cả file. Hãy kiểm tra lại dữ liệu.")
    for key in (exo, endo):
        if key != NO_PEAK and key not in selected:
            raise gr.Error("Segment phân tích đỉnh phải nằm trong các segment đã chọn để vẽ.")


def draw_dsc_chart(df: pd.DataFrame, graph_title: str, dsc_ps: SimpleNamespace):
    """Vẽ biểu đồ DSC chuẩn SPEC."""
    df = normalize_dsc_columns(df)
    mpl.rcParams["font.family"] = "Arial"

    sample_name = dsc_ps.sample_name or dsc_ps.file_stub
    mass_mg = float(dsc_ps.sample_mass_mg) if dsc_ps.sample_mass_mg > 0 else 1.0
    lw = 2.5
    fw = "bold"

    selected = getattr(dsc_ps, "selected_segments", None)
    exo_key = getattr(dsc_ps, "exo_segment", NO_PEAK)
    endo_key = getattr(dsc_ps, "endo_segment", NO_PEAK)
    if selected is None:  # compatibility with callers using the old configuration
        keys = segment_keys(df)
        exo_key = ("1" if "Segment" in df.columns else ALL_DATA) if dsc_ps.enable_exo else NO_PEAK
        endo_key = ("2" if "Segment" in df.columns else ALL_DATA) if dsc_ps.enable_endo else NO_PEAK
        selected = [key for key in keys if key in (exo_key, endo_key)]
    validate_segment_selection(df, selected, exo_key, endo_key)
    peaks = []
    for key, enabled, low, high, mode in (
        (exo_key, dsc_ps.enable_exo, dsc_ps.exo_t_min, dsc_ps.exo_t_max, "exo"),
        (endo_key, dsc_ps.enable_endo, dsc_ps.endo_t_min, dsc_ps.endo_t_max, "endo"),
    ):
        if enabled and key != NO_PEAK:
            result, bounds, automatic = resolve_dsc_peak(segment_data(df, key), low, high, mode, mass_mg)
            peaks.append((mode, result))
            if automatic:
                phase = "Endo" if mode == "endo" else "Exo"
                gr.Warning(
                    f"{dsc_ps.file_stub} — {phase} tự động: {bounds[0]:.2f} đến {bounds[1]:.2f} °C. "
                    "Cần kiểm tra lại vùng tích phân/baseline và các thông số peak. "
                    "Enthalpy là giá trị nhập tay, không xác nhận kết quả tự động.",
                    duration=15,
                )
    fig, ax = plt.subplots(figsize=(15, 7.8))
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")
    palette = ["#2563eb", "#07856a", "#805ad5", "#bf8700", "#64748b"]
    for i, key in enumerate(selected):
        part = segment_data(df, key)
        color = "#ff3b00" if key == endo_key else "#111111" if key == exo_key else palette[i % len(palette)]
        label = f"{sample_name} — {segment_label(key)}"
        if dsc_ps.label_phase and key == endo_key:
            label += f" — {dsc_ps.label_phase}"
        ax.plot(part["Temperature"], part["DSC_mW"], color=color, linewidth=lw, label=label)

    info_fontsize = 14

    def render_peak_overlay(peak_res, color_hex, text_dx, text_dy):
        sub_p, base_p = peak_res["sub"], peak_res["baseline"]
        ax.plot(sub_p["Temperature"], base_p, color=color_hex, linestyle="--", linewidth=1.0)
        ax.fill_between(sub_p["Temperature"], base_p, sub_p["DSC_mW"], color="#f0f0f0", alpha=0.55)
        for idx in range(0, len(sub_p), max(1, len(sub_p) // 18)):
            ax.plot(
                [sub_p["Temperature"].iloc[idx]] * 2,
                [base_p[idx], sub_p["DSC_mW"].iloc[idx]],
                color="#999999",
                linestyle="--",
                linewidth=0.6,
                alpha=0.7,
            )
        for end_i in [0, -1]:
            ax.plot(
                [sub_p["Temperature"].iloc[end_i]] * 2,
                [base_p[end_i] - 0.7, base_p[end_i] + 0.7],
                color="#1a45ff",
                linewidth=1.1,
            )
        ax.plot(peak_res["peak_temp"], peak_res["peak_dsc"], marker="x", markersize=7, color=color_hex, markeredgewidth=1.5)
        ax.plot([peak_res["onset_temp"], peak_res["tan1"][0]], [peak_res["onset_y"], peak_res["tan1"][1]], color=color_hex, linestyle="--", linewidth=0.9)
        ax.plot([peak_res["endset_temp"], peak_res["tan2"][0]], [peak_res["endset_y"], peak_res["tan2"][1]], color=color_hex, linestyle="--", linewidth=0.9)

        integ_val = dsc_ps.integration_dsc if dsc_ps.integration_dsc != 0 else peak_res["integration_mj"]
        enth_val = float(dsc_ps.enthalpy_dsc)
        peak_val = dsc_ps.peak_value_dsc if dsc_ps.peak_value_dsc != 0 else peak_res["peak_temp"]
        orig_val = dsc_ps.origin_point_dsc if dsc_ps.origin_point_dsc != 0 else peak_res["onset_temp"]
        end_val = dsc_ps.end_point_dsc if dsc_ps.end_point_dsc != 0 else peak_res["endset_temp"]

        info_text = (
            f"All Info Of Peak:\n"
            f"Integration:{integ_val:.3f}mJ\n"
            f"Enthalpy:{enth_val:.3f}J/g\n"
            f"Peak Value:{peak_val:.3f}°C\n"
            f"Origin Point:{orig_val:.3f}°C\n"
            f"End Point:{end_val:.3f}°C"
        )

        peak_x, peak_y = peak_res["peak_temp"], peak_res["peak_dsc"]
        ax.annotate(
            info_text,
            xy=(peak_x, peak_y),
            xytext=(peak_x + text_dx, peak_y + text_dy),
            textcoords="data",
            fontsize=info_fontsize,
            fontweight=fw,
            color=color_hex,
            va="top",
            ha="left",
            linespacing=1.4,
            arrowprops=dict(arrowstyle="-", linestyle="--", color=color_hex, linewidth=0.8, shrinkA=8, shrinkB=4),
            bbox=dict(facecolor="white", edgecolor="none", alpha=0.85, pad=2),
        )

    for mode, result in peaks:
        if mode == "exo":
            render_peak_overlay(result, color_hex="#111111", text_dx=12.0, text_dy=-1.5)
        else:
            render_peak_overlay(result, color_hex="#ff3b00", text_dx=11.5, text_dy=9.5)

    x_lbl = "Temperature (°C)" if dsc_ps.x_axis_title in ("", "Default") else dsc_ps.x_axis_title
    y_lbl = "DSC (mW)" if dsc_ps.y_axis_title in ("", "Default") else dsc_ps.y_axis_title
    ax.set_xlabel(x_lbl, fontsize=16, fontweight=fw, labelpad=16, color="#111111")
    ax.set_ylabel(y_lbl, fontsize=16, fontweight=fw, labelpad=16, color="#111111")

    if graph_title and graph_title.strip():
        ax.set_title(graph_title, fontsize=20, fontweight=fw)

    if dsc_ps.offset_min != -999 and dsc_ps.offset_max != -999:
        ax.set_xlim(dsc_ps.offset_min, dsc_ps.offset_max)

    y_bot, y_top = ax.get_ylim()
    ax.set_ylim(y_bot, y_top + 0.12 * (y_top - y_bot))

    x_left, x_right = ax.get_xlim()
    y_bot, y_top = ax.get_ylim()
    y_span, x_span = y_top - y_bot, x_right - x_left
    ax.annotate("", xy=(x_left + 0.025 * x_span, y_top - 0.03 * y_span),
                xytext=(x_left + 0.025 * x_span, y_top - 0.11 * y_span),
                arrowprops=dict(arrowstyle="-|>", color="#1b7a2b", lw=1.3, mutation_scale=12))
    ax.text(x_left + 0.035 * x_span, y_top - 0.045 * y_span, "Exothermic",
            fontsize=12, fontweight=fw, color="#111111")

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#111111")
    ax.spines["left"].set_linewidth(1.2)
    ax.spines["bottom"].set_color("#111111")
    ax.spines["bottom"].set_linewidth(1.2)

    major_step = dsc_ps.scale_temp if dsc_ps.scale_temp >= 1 else 5
  
    ax.xaxis.set_major_locator(MultipleLocator(major_step))
    ax.xaxis.set_minor_locator(MultipleLocator(max(1, major_step / 5)))

    y_step = dsc_ps.scale_y if (getattr(dsc_ps, "scale_y", 0) and dsc_ps.scale_y > 0) else 2.5
    ax.yaxis.set_major_locator(MultipleLocator(y_step))
    ax.yaxis.set_minor_locator(MultipleLocator(y_step / 5))

    ax.tick_params(axis="both", colors="#111111", labelsize=16)
    # ax.xaxis.set_major_locator(MultipleLocator(major_step))
    # ax.xaxis.set_minor_locator(MultipleLocator(max(1, major_step / 5)))
    # ax.tick_params(axis="both", colors="#111111", labelsize=16)
    ax.set_axisbelow(True)
    ax.yaxis.grid(True, which="major", linestyle="--", linewidth=0.8, color="#cbd5e1", alpha=0.75)

    for lbl in ax.get_xticklabels() + ax.get_yticklabels():
        lbl.set_fontweight(fw)

    ax.legend(loc="upper right", frameon=True, fancybox=False, edgecolor="#cccccc", prop={"weight": fw, "size": 16})

    if dsc_ps.show_executor:
        draw_ex(ax, dsc_ps.file_stub, dsc_ps.executor_name)

    clean_title = (graph_title or f"{sample_name}_DSC").replace("\n", " - ").replace("\r", "")
    safe_name = re.sub(r'[\\/*?:"<>|]', "-", clean_title).strip() or "DSC_Chart"
    output_dir = getattr(dsc_ps, "output_dir", None)
    prefix = getattr(dsc_ps, "output_prefix", "")
    img_path = os.path.join(output_dir or ".", f"{prefix}{safe_name}.png")
    try:
        fig.savefig(img_path, dpi=int(dsc_ps.dpi_setting), bbox_inches="tight")
    finally:
        plt.close(fig)
    return img_path


def run_dsc_tab_plot(
    dsc_files, dsc_title, dsc_executor_name, dsc_show_executor,
    dsc_sample_mass, dsc_label_phase, dsc_integration, dsc_enthalpy,
    dsc_peak_value, dsc_origin_point, dsc_end_point,
    dsc_selected_segments, dsc_exo_segment, dsc_exo_min, dsc_exo_max,
    dsc_endo_segment, dsc_endo_min, dsc_endo_max,
    dsc_offset_min, dsc_offset_max, dsc_scale_temp, dsc_scale_y,
    dsc_x_axis_title, dsc_y_axis_title, dsc_dpi
):
    if not dsc_files:
        raise gr.Error("Vui lòng upload ít nhất một file dữ liệu DSC (.mdsc, .txt, .xlsx).")
    if dsc_show_executor and dsc_executor_name == "Sửa lại thành tên người thực hiện":
        raise gr.Error("Vui lòng đổi lại tên người thực hiện.")
    dsc_exo_segment = dsc_exo_segment or NO_PEAK
    dsc_endo_segment = dsc_endo_segment or NO_PEAK
    has_peak = dsc_exo_segment != NO_PEAK or dsc_endo_segment != NO_PEAK
    if has_peak and (dsc_enthalpy is None or not np.isfinite(float(dsc_enthalpy)) or float(dsc_enthalpy) <= 0):
        raise gr.Error("Vui lòng nhập Enthalpy (J/g) lớn hơn 0 khi phân tích đỉnh.")

    if not has_peak and dsc_enthalpy is not None:
        gr.Warning("Đã nhập Enthalpy nhưng chưa chọn segment phân tích đỉnh Exo/Endo. "
                   "Vui lòng kiểm tra lại nếu cần phân tích peak.", duration=15)

    files_list = dsc_files if isinstance(dsc_files, list) else [dsc_files]
    # Validate all files before drawing; do not silently skip missing segments.
    loaded = [read_dsc_file(file) for file in files_list]
    for df, *_ in loaded:
        validate_segment_selection(df, dsc_selected_segments, dsc_exo_segment, dsc_endo_segment)
    output_dir = tempfile.mkdtemp(prefix="drawing_dsc_")
    image_paths = []
    for index, (df, file_stub, sample_name, sample_mass) in enumerate(loaded, 1):
        final_mass = dsc_sample_mass if (dsc_sample_mass and dsc_sample_mass > 0) else sample_mass
        dsc_ps = SimpleNamespace(
            file_stub=file_stub,
            sample_name=sample_name,
            sample_mass_mg=final_mass,
            enable_exo=dsc_exo_segment != NO_PEAK,
            selected_segments=dsc_selected_segments,
            exo_segment=dsc_exo_segment,
            endo_segment=dsc_endo_segment,
            output_dir=output_dir,
            output_prefix=f"{index:02d}_",
            exo_t_min=dsc_exo_min,
            exo_t_max=dsc_exo_max,
            enable_endo=dsc_endo_segment != NO_PEAK,
            endo_t_min=dsc_endo_min,
            endo_t_max=dsc_endo_max,
            label_phase=dsc_label_phase,
            integration_dsc=dsc_integration,
            enthalpy_dsc=dsc_enthalpy,
            peak_value_dsc=dsc_peak_value,
            origin_point_dsc=dsc_origin_point,
            end_point_dsc=dsc_end_point,
            offset_min=dsc_offset_min,
            offset_max=dsc_offset_max,
            scale_temp=dsc_scale_temp,
            scale_y=dsc_scale_y,
            x_axis_title=dsc_x_axis_title,
            y_axis_title=dsc_y_axis_title,
            show_executor=dsc_show_executor,
            executor_name=dsc_executor_name,
            dpi_setting=dsc_dpi,
             
        )
        img_path = draw_dsc_chart(df, dsc_title, dsc_ps)
        image_paths.append(img_path)

    gr.Success(f"Vẽ thành công {len(image_paths)} biểu đồ DSC!")
    return image_paths, image_paths


def build_dsc_tab(show_executor_setting: bool = False):
    """Dựng toàn bộ giao diện Tab DSC Analysis."""
    with gr.Row():
        dsc_file = gr.File(
            label="Upload DSC data files (.mdsc, .txt, .xlsx, .xls)",
            file_types=[".mdsc", ".txt", ".xlsx", ".xls"],
            file_count="multiple"
        )
        dsc_title = gr.Textbox(value="", label="Chart Title (Để trống = chuẩn SPEC không tiêu đề)")

    dsc_segment_info = gr.Textbox(label="Segment phát hiện trong file", lines=3, interactive=False)
    dsc_selected_segments = gr.CheckboxGroup(
        choices=[], value=[], label="Segments to plot", interactive=True
    )
    gr.Markdown("Chọn một hoặc nhiều segment để vẽ. Phân tích đỉnh là tùy chọn riêng.")
    with gr.Row():
        dsc_enthalpy = gr.Number(value=None, label="Enthalpy (J/g) [Bắt buộc khi phân tích đỉnh]")
        dsc_sample_mass = gr.Number(value=0, label="Sample Mass (mg) [0 = tự đọc từ file]")
        dsc_label_phase = gr.Textbox(value="Melting Phase", label="Label for Phase")

    gr.Markdown("**Lưu ý:** Nếu chỉ nhập Enthalpy và để Temp Min/Max tự động, "
                "hãy kiểm tra lại baseline, vùng tích phân và thông số peak trước khi sử dụng kết quả.")
    with gr.Row():
        dsc_exo_segment = gr.Dropdown(choices=peak_choices([]), value=NO_PEAK, label="Exothermic peak segment", interactive=True)
        dsc_exo_min = gr.Number(value=0, label="Exo Temp Min (°C) [Cả hai = 0: Tự động]")
        dsc_exo_max = gr.Number(value=0, label="Exo Temp Max (°C) [Cả hai = 0: Tự động]")

    with gr.Row():
        dsc_endo_segment = gr.Dropdown(choices=peak_choices([]), value=NO_PEAK, label="Endothermic peak segment", interactive=True)
        dsc_endo_min = gr.Number(value=0, label="Endo Temp Min (°C) [Cả hai = 0: Tự động]")
        dsc_endo_max = gr.Number(value=0, label="Endo Temp Max (°C) [Cả hai = 0: Tự động]")

    with gr.Accordion("⚙ Tùy chỉnh nâng cao (Tọa độ trục & Thông số ghi đè)", open=False):
        with gr.Row():
            dsc_offset_min = gr.Number(value=-999, label="Temp Min Limit (-999 = Auto)")
            dsc_offset_max = gr.Number(value=-999, label="Temp Max Limit (-999 = Auto)")
            dsc_scale_temp = gr.Slider(1, 20, value=5, step=1, label="Temperature Scale")
            dsc_scale_y = gr.Number(value=2.5, minimum=0.1, step=0.5, label="DSC Scale (mW)")
        with gr.Row():
            dsc_x_axis_title = gr.Textbox(value="Default", label="X-axis title")
            dsc_y_axis_title = gr.Textbox(value="Default", label="Y-axis title")
            dsc_dpi = gr.Number(value=300, minimum=72, label="DPI Setting")
        with gr.Row():
            dsc_integration = gr.Number(value=0, label="Integration (0 = Auto)")
            dsc_peak_value = gr.Number(value=0, label="Peak Value (0 = Auto)")
            dsc_origin_point = gr.Number(value=0, label="Origin Point (0 = Auto)")
            dsc_end_point = gr.Number(value=0, label="End Point (0 = Auto)")
        
        dsc_executor_name = gr.Textbox(value="Sửa lại thành tên người thực hiện", label="Tên người thực hiện")
        with gr.Row():
            dsc_show_executor = gr.Checkbox(label="Hiển thị người thực hiện", value=False)

    dsc_run_btn = gr.Button("🚀 Run DSC Plot", variant="primary")
    dsc_gallery = gr.Gallery(label="DSC Charts", height=700, columns=1)
    dsc_png = gr.File(label="Download PNG", file_count="multiple", interactive=False)

    def load_segments(files):
        keys, summary = discover_dsc_segments(files)
        # Preserve the previous Seg 2 default when available. Otherwise plot
        # the last available segment with no assumed peak assignment.
        selected = ["2"] if "2" in keys else keys[-1:]
        endo = "2" if "2" in selected else (ALL_DATA if ALL_DATA in selected else NO_PEAK)
        return (gr.update(choices=choices_for_segments(keys), value=selected), summary,
                gr.update(choices=peak_choices(selected), value=NO_PEAK),
                gr.update(choices=peak_choices(selected), value=endo), [], [])

    def update_peak_segments(selected, exo, endo):
        selected = selected or []
        return (gr.update(choices=peak_choices(selected), value=exo if exo in selected else NO_PEAK),
                gr.update(choices=peak_choices(selected), value=endo if endo in selected else NO_PEAK),
                [], [])

    dsc_file.change(load_segments, inputs=dsc_file,
                    outputs=[dsc_selected_segments, dsc_segment_info, dsc_exo_segment,
                             dsc_endo_segment, dsc_gallery, dsc_png])
    dsc_selected_segments.input(update_peak_segments,
                                inputs=[dsc_selected_segments, dsc_exo_segment, dsc_endo_segment],
                                outputs=[dsc_exo_segment, dsc_endo_segment, dsc_gallery, dsc_png])

    dsc_run_btn.click(
        fn=run_dsc_tab_plot,
        inputs=[
            dsc_file, dsc_title, dsc_executor_name, dsc_show_executor,
            dsc_sample_mass, dsc_label_phase, dsc_integration, dsc_enthalpy,
            dsc_peak_value, dsc_origin_point, dsc_end_point,
            dsc_selected_segments, dsc_exo_segment, dsc_exo_min, dsc_exo_max,
            dsc_endo_segment, dsc_endo_min, dsc_endo_max,
            dsc_offset_min, dsc_offset_max, dsc_scale_temp, dsc_scale_y,
            dsc_x_axis_title, dsc_y_axis_title, dsc_dpi
        ],
        outputs=[dsc_gallery, dsc_png]
    )