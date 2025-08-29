
import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import numpy as np
from datetime import timedelta
import tempfile
import os
import webbrowser

st.set_page_config(page_title="Excel Sensor Visualizer & Trend Analyzer", layout="wide")

# -------------------------
# Data Loading Helpers
# -------------------------
def load_excel(file):
    return pd.ExcelFile(file)

def load_sheet(file, sheet_name):
    df = pd.read_excel(file, sheet_name=sheet_name)
    df.columns = df.columns.str.strip()
    # Drop unnamed columns
    df = df.loc[:, ~df.columns.str.startswith("Unnamed")]
    # Standardize Date/Time column
    if "Date/Time" in df.columns:
        df["Date/Time"] = pd.to_datetime(df["Date/Time"], errors="coerce", dayfirst=True)
        df = df.dropna(subset=["Date/Time"]).sort_values("Date/Time").reset_index(drop=True)
    return df

# -------------------------
# Trend Insights (lightweight placeholder to match your app-5 feel)
# -------------------------
def generate_trend_insights(df, sensor_columns):
    insights = []
    for col in sensor_columns:
        s = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(s) < 2:
            continue
        diffs = s.diff().fillna(0)
        insights.append({
            "sensor": col,
            "min": float(np.nanmin(s)) if len(s) else None,
            "max": float(np.nanmax(s)) if len(s) else None,
            "mean": float(np.nanmean(s)) if len(s) else None,
            "stability": "Stable" if diffs.abs().mean() < 0.5 else "Variable"
        })
    return insights

def render_insights_html(insights):
    html = """
    <html><head><style>
    body {font-family: 'Segoe UI', sans-serif; background: #f4f6f8; margin: 0; padding: 20px;}
    h1 {text-align: center; color: #333;}
    .dashboard {display: flex; flex-wrap: wrap; justify-content: center; gap: 20px; margin-top: 30px;}
    .card {background: #fff; border-radius: 10px; padding: 20px; width: 360px; box-shadow: 0 4px 8px rgba(0,0,0,0.1);}
    .card h2 {margin-top: 0; color: #2c3e50; font-size: 20px;}
    .stat {font-size: 15px; margin: 6px 0;}
    .stat b {color: #2a7de1;}
    </style></head><body>
    <h1>Trend Insights Dashboard</h1>
    <div class='dashboard'>"""
    for i in insights:
        html += f"""
        <div class='card'>
            <h2>{i['sensor']}</h2>
            <div class='stat'><b>Min:</b> {i['min']}</div>
            <div class='stat'><b>Max:</b> {i['max']}</div>
            <div class='stat'><b>Mean:</b> {round(i['mean'], 3) if i['mean'] is not None else None}</div>
            <div class='stat'><b>Stability:</b> {i['stability']}</div>
        </div>"""
    html += "</div></body></html>"
    return html

# -------------------------
# Plotting
# -------------------------
def add_day_labels(df):
    # Adds a 'Day' number starting from 1 for the first date in df
    date_only = df["Date/Time"].dt.normalize()
    day_map = (date_only - date_only.min()).dt.days + 1
    return day_map

def plot_graph(
    df,
    threshold_vals,
    y_step,
    x_format_choice,
    tick_unit,
    tick_interval_value,
    title,
    show_line,
    selected_hour
):
    fig = go.Figure()

    # Determine which columns are sensors (skip first 3 if typical format is [Date/Time, ... meta ... sensors...])
    # Fall back to all numeric columns except Date/Time if structure differs.
    if len(df.columns) > 3:
        sensor_cols = [c for c in df.columns[3:] if c != "Day"]
    else:
        sensor_cols = [c for c in df.columns if c not in ["Date/Time", "Day"] and pd.api.types.is_numeric_dtype(df[c])]

    # Plot traces
    for col in sensor_cols:
        fig.add_trace(go.Scatter(
            x=df["Date/Time"],
            y=pd.to_numeric(df[col], errors="coerce"),
            mode="lines",
            name=str(col),
            connectgaps=True
        ))

    # Threshold lines
    if threshold_vals:
        for t in threshold_vals:
            if t is None:
                continue
            try:
                t_val = float(t)
            except:
                continue
            fig.add_hline(y=t_val, line=dict(dash="dot"))

    # Red vertical line (Hour marker) with label "0 hours" (changed per request)
    if show_line and selected_hour is not None:
        t0 = df["Date/Time"].min()
        x_at = t0 + pd.to_timedelta(int(selected_hour), unit="h")
        fig.add_vline(x=x_at, line=dict(width=2), line_color="red")
        fig.add_annotation(
            x=x_at, y=1.02, xref="x", yref="paper",
            text=f"0 hours" if int(selected_hour) == 0 else f"{int(selected_hour)} hours",
            showarrow=False, font=dict(size=12)
        )

    # X axis format & tick interval (supports hours or minutes)
    # x_format_choice: "Day-based" or "Date/Time"
    if x_format_choice == "Day-based":
        # Show day numbers in hover; keep datetime axis for plotting
        df = df.copy()
        df["Day"] = add_day_labels(df)
        hovertemplate = "%{x|%d/%m/%Y %H:%M}<br>Day %{customdata}"
        customdata = np.array(df["Day"]).reshape(-1, 1)
        for i in range(len(fig.data)):
            fig.data[i].update(hovertemplate=hovertemplate, customdata=customdata)
        x_title = ""  # (User requested to often keep x-axis label hidden in earlier iterations)
    else:
        x_title = ""

    # Compute dtick (milliseconds) based on unit + interval, default to 1 hour
    if tick_unit == "Hours":
        dtick_ms = int(max(1, tick_interval_value)) * 3600 * 1000
    else:  # Minutes
        dtick_ms = int(max(1, tick_interval_value)) * 60 * 1000

    # Enforce straight x‑labels (tickangle=0) and show both horizontal & vertical grid lines
    fig.update_xaxes(
        tickangle=0,
        showgrid=True,
        dtick=dtick_ms,
        ticklabelmode="instant"
    )
    fig.update_yaxes(
        showgrid=True
    )

    fig.update_layout(
        title=title or "Excel Sensor Visualizer & Trend Analyzer",
        xaxis_title=x_title,
        yaxis_title="Value",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=40, r=20, t=60, b=40),
        hovermode="x unified",
    )

    return fig

# -------------------------
# UI
# -------------------------
def main():
    st.title("Excel Sensor Visualizer & Trend Analyzer")

    with st.sidebar:
        st.header("1) Upload Excel")
        uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx", "xls"])

        st.header("2) View Mode")
        mode = st.radio("Pick a view", ["Graph", "Trend Insights"], horizontal=True)

    if not uploaded_file:
        st.info("Upload an Excel file to begin.")
        return

    # Load sheets
    xls = load_excel(uploaded_file)
    sheet = st.selectbox("Sheet", xls.sheet_names)

    df = load_sheet(uploaded_file, sheet)
    if df.empty or "Date/Time" not in df.columns:
        st.error("Couldn't find a valid 'Date/Time' column after parsing. Please check your sheet.")
        return

    if mode == "Graph":
        with st.expander("Thresholds & Steps", expanded=False):
            cols = st.columns([1,1,1])
            with cols[0]:
                t1 = st.text_input("Threshold 1 (optional)", "")
            with cols[1]:
                t2 = st.text_input("Threshold 2 (optional)", "")
            with cols[2]:
                y_step = st.number_input("Y-axis tick step (optional)", min_value=0.0, value=0.0, step=0.5)
            threshold_vals = [v for v in [t1, t2] if str(v).strip() != ""]

        with st.expander("X-axis Format & Interval", expanded=True):
            x_format_choice = st.radio("X-axis label mode", ["Date/Time", "Day-based"], horizontal=True)
            tick_unit = st.selectbox("Tick unit", ["Hours", "Minutes"], index=0)
            if tick_unit == "Hours":
                tick_interval_value = st.number_input("Tick every (hours)", min_value=1, value=1, step=1)
            else:
                tick_interval_value = st.number_input("Tick every (minutes)", min_value=1, value=30, step=1)

        with st.expander("Hour Marker (Red Vertical Line)", expanded=False):
            show_line = st.checkbox("Enable red vertical line for hour marker", value=False)
            selected_hour = None
            if show_line:
                min_time = df["Date/Time"].min()
                max_time = df["Date/Time"].max()
                total_hours = int((max_time - min_time).total_seconds() // 3600)
                selected_hour = st.slider("Hour since start", 0, max(0, total_hours), value=0)

        fig = plot_graph(
            df=df,
            threshold_vals=threshold_vals,
            y_step=None,  # y_step input kept for parity; Plotly auto unless we later choose to set tick0/dtick on y
            x_format_choice=x_format_choice,
            tick_unit=tick_unit,
            tick_interval_value=tick_interval_value,
            title=uploaded_file.name,
            show_line=show_line,
            selected_hour=selected_hour
        )
        st.plotly_chart(fig, use_container_width=True)

    else:
        insights = generate_trend_insights(df, df.columns[3:] if len(df.columns) > 3 else df.select_dtypes('number').columns)
        st.components.v1.html(render_insights_html(insights), height=600, scrolling=True)

if __name__ == "__main__":
    main()
