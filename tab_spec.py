"""Independent SPEC workflow. Raw files are never modified."""
import json
import tempfile
from pathlib import Path
import uuid

import gradio as gr
import pandas as pd
import matplotlib.pyplot as plt

from tab_processed_data import load_logger_file


def read_spec(file, normalize):
    if not file:
        raise gr.Error("Vui lòng chọn file.")
    path = str(getattr(file, "name", file))
    if Path(path).suffix.lower() == ".xls":
        try:
            df = pd.read_excel(path)
        except Exception:
            df = load_logger_file(path, mode=2)
    else:
        df = load_logger_file(path, mode=2)
    if "Log Time" in df.columns and "datetime" not in df.columns:
        df = df.rename(columns={"Log Time": "datetime"})
    df = normalize(df).sort_values("datetime", kind="stable").reset_index(drop=True)
    if len(df) < 2:
        raise gr.Error("Cần ít nhất hai mẫu thời gian.")
    for col in df.columns:
        if col != "datetime":
            df[col] = pd.to_numeric(df[col].astype("string").str.strip().str.replace(",", ".", regex=False), errors="coerce")
    return df


def trim_spec(df, minutes):
    if df is None or minutes is None:
        raise gr.Error("Hãy tải dữ liệu trước.")
    elapsed = (df.datetime - df.datetime.iloc[0]).dt.total_seconds() / 60
    result = df.loc[elapsed <= float(minutes) + 1e-7].copy()
    if len(result) < 2:
        raise gr.Error("Điểm cắt phải giữ ít nhất hai mẫu.")
    return result


def join_spec(charge, discharge, columns):
    if not columns:
        raise gr.Error("Chọn ít nhất một cảm biến chung.")
    for col in columns:
        if col not in charge or col not in discharge:
            raise gr.Error(f"Cảm biến không có trong cả hai file: {col}")
        if not charge[col].notna().any() or not discharge[col].notna().any():
            raise gr.Error(f"Cảm biến không có dữ liệu hợp lệ ở cả hai giai đoạn: {col}")
    a = charge[["datetime", *columns]].copy()
    b = discharge[["datetime", *columns]].copy()
    diffs = b.datetime.diff()
    positive = diffs[diffs > pd.Timedelta(0)]
    step = positive.median() if not positive.empty else pd.Timedelta(minutes=1)
    b["datetime"] = a.datetime.iloc[-1] + step + (b.datetime - b.datetime.iloc[0])
    return pd.concat([a, b], ignore_index=True)


def parse_sensor_labels(raw):
    try:
        labels = json.loads(raw or "{}")
        if not isinstance(labels, dict) or not all(isinstance(k, str) and isinstance(v, str) for k, v in labels.items()):
            raise ValueError("Expected a JSON object with string keys and values.")
        return labels
    except (ValueError, TypeError) as exc:
        raise gr.Error(f"Sensor labels JSON không hợp lệ: {exc}") from exc


def resolve_labels(columns, raw):
    labels = { "".join(k.split()).casefold(): v for k, v in parse_sensor_labels(raw).items() }
    return {c: labels.get("".join(str(c).split()).casefold(), str(c)) for c in (columns or [])}


def preview(df, minutes, columns, raw_labels="{}"):
    if df is None:
        return None
    elapsed = (df.datetime - df.datetime.iloc[0]).dt.total_seconds() / 60
    fig, ax = plt.subplots(figsize=(8, 3.5))
    for col, label in resolve_labels(columns, raw_labels).items():
        if col in df:
            ax.plot(elapsed, df[col], label=label, linewidth=1)
    if minutes is not None:
        ax.axvline(minutes, color="red", linestyle="--")
        ax.axvspan(minutes, elapsed.iloc[-1], color="red", alpha=.1)
    ax.set(xlabel="Time (min)", ylabel="Temperature (°C)")
    ax.grid(alpha=.25)
    if ax.get_legend_handles_labels()[0]:
        ax.legend()
    fig.tight_layout()
    plt.close(fig)
    return fig


def build_spec_tab(normalize, plotter, font_builder, config_builder, detect_columns, default_labels="{}"):
    gr.Markdown("### SPEC — Charging & Discharging")
    gr.Markdown("Tải hai file, chọn cảm biến chung và thời điểm kết thúc mỗi giai đoạn. Vùng đỏ sẽ bị loại bỏ.")
    a_state, b_state = gr.State(), gr.State()
    with gr.Row():
        with gr.Column():
            a_file = gr.File(label="Charging file", file_types=[".xlsx", ".xls", ".xlsm", ".csv"])
            a_end = gr.Slider(0, 1, value=0, step=0.001, label="Charging end (minutes)")
            a_plot = gr.Plot(label="Charging preview")
        with gr.Column():
            b_file = gr.File(label="Discharging file", file_types=[".xlsx", ".xls", ".xlsm", ".csv"])
            b_end = gr.Slider(0, 1, value=0, step=0.001, label="Discharging end (minutes)")
            b_plot = gr.Plot(label="Discharging preview")
    sensors = gr.CheckboxGroup(label="Common sensors")
    labels = gr.Textbox(label="Sensor labels (JSON)", value=default_labels, lines=10)
    gr.Markdown("Đổi tên hiển thị theo tên cột gốc, giống tab Plot Thermal Data. Ví dụ: `{\"sensor3\": \"PCM center\", \"sensor8\": \"Ambient\"}`. Nhãn không đổi tên cột Excel.")
    status = gr.Markdown()
    with gr.Row():
        mean = gr.Number(value=0, minimum=0, label="Mean time (minutes; 0 = raw)")
        scale = gr.Number(value=5, minimum=0.1, label="Temperature scale (°C)")
    run = gr.Button("Run SPEC", variant="primary")
    chart = gr.Image(label="SPEC chart", type="filepath")
    with gr.Row():
        png = gr.File(label="Download PNG")
        excel = gr.File(label="Download joined Excel")

    def load_both(af, bf, raw_labels):
        a = read_spec(af, normalize) if af else None
        b = read_spec(bf, normalize) if bf else None
        def duration(df):
            return float((df.datetime.iloc[-1] - df.datetime.iloc[0]).total_seconds()/60) if df is not None else None
        def candidates(df):
            if df is None:
                return []
            left, _ = detect_columns(df, parse_sensor_labels(raw_labels), {}, True)
            return list(left)
        ac, bc = candidates(a), candidates(b)
        common = [c for c in ac if c in bc] if a is not None and b is not None else ac or bc
        ae, be = duration(a), duration(b)
        msg = "Chọn hai file để bắt đầu."
        if a is not None and b is not None:
            msg = "Cảm biến chung: " + (", ".join(common) or "Không có")
            unmatched = sorted(set(ac) ^ set(bc))
            if unmatched:
                msg += " | Không khớp (không nối): " + ", ".join(unmatched)
        return a, b, gr.update(maximum=max(ae or 0, 0.001), value=ae or 0), gr.update(maximum=max(be or 0, 0.001), value=be or 0), gr.update(choices=[(f"{c} — {label}" if label != c else str(c), c) for c, label in resolve_labels(common, raw_labels).items()], value=common), preview(a, ae, common, raw_labels), preview(b, be, common, raw_labels), msg, None, None, None

    for file in (a_file, b_file):
        file.change(load_both, [a_file,b_file,labels], [a_state,b_state,a_end,b_end,sensors,a_plot,b_plot,status,chart,png,excel])

    def refresh_one(df, end, cols, raw_labels):
        return preview(df, end, cols, raw_labels), None, None, None

    # Only redraw the edited phase, and only after releasing the slider.
    a_end.release(refresh_one, [a_state,a_end,sensors,labels], [a_plot,chart,png,excel])
    b_end.release(refresh_one, [b_state,b_end,sensors,labels], [b_plot,chart,png,excel])

    def refresh_both(a,b,ae,be,cols,raw_labels):
        return preview(a,ae,cols,raw_labels), preview(b,be,cols,raw_labels), None, None, None
    sensors.input(refresh_both,[a_state,b_state,a_end,b_end,sensors,labels],[a_plot,b_plot,chart,png,excel])

    def refresh_labels(a,b,ae,be,selected,raw_labels):
        mapping = parse_sensor_labels(raw_labels)
        def candidates(df):
            return list(detect_columns(df, mapping, {}, True)[0]) if df is not None else []
        ac, bc = candidates(a), candidates(b)
        common = [c for c in ac if c in bc] if a is not None and b is not None else ac or bc
        chosen = [c for c in (selected or []) if c in common]
        display = resolve_labels(common, raw_labels)
        choices = [(f"{c} — {display[c]}" if display[c] != c else str(c), c) for c in common]
        return gr.update(choices=choices, value=chosen), preview(a,ae,chosen,raw_labels), preview(b,be,chosen,raw_labels), None, None, None

    labels.change(refresh_labels,[a_state,b_state,a_end,b_end,sensors,labels],[sensors,a_plot,b_plot,chart,png,excel])
    for field in (mean, scale):
        field.change(lambda: (None,None,None), [], [chart,png,excel])

    def generate(a,b,ae,be,cols,mean_time,temp_scale,raw_labels):
        if a is None or b is None:
            raise gr.Error("Cần cả file sạc và file xả.")
        if mean_time is None or mean_time < 0 or temp_scale is None or temp_scale <= 0:
            raise gr.Error("Thông số biểu đồ không hợp lệ.")
        if ae is None or be is None or ae < 0 or be < 0:
            raise gr.Error("Thời điểm cắt không hợp lệ.")
        for df, end in ((a,ae),(b,be)):
            if end > (df.datetime.iloc[-1]-df.datetime.iloc[0]).total_seconds()/60 + 1e-7:
                raise gr.Error("Điểm cắt vượt quá thời lượng file.")
        a, b = trim_spec(a,ae), trim_spec(b,be)
        merged = join_spec(a,b,cols)
        folder = Path(tempfile.mkdtemp(prefix="spec_"))
        out = folder / "spec_joined.xlsx"
        merged.to_excel(out,index=False)
        fonts = font_builder(20,16,16,2,"bold","Arial","",False,False,[None],[None],16,16,0,300,False)
        cfg = config_builder(resolve_labels(cols, raw_labels),{},"Hours",mean_time,"best",-999,-999,temp_scale,"Default","Default","Default","SPEC",0,"best",12,0,"best",12,"Laboratory",False,{},fonts,"EN","SPEC")
        cfg["output_path"] = str(folder / "render.png")
        path = Path(plotter(merged,"","SPEC",0,cfg))
        dest = folder / ("SPEC_" + uuid.uuid4().hex[:8] + ".png")
        path.replace(dest)
        summary = f"Charging: {len(a)} mẫu | Discharging: {len(b)} mẫu | Total: {len(merged)} mẫu"
        return str(dest),str(dest),str(out),summary

    run.click(generate,[a_state,b_state,a_end,b_end,sensors,mean,scale,labels],[chart,png,excel,status],concurrency_limit=1)
