"""
Simple CSV Explorer Web App using Streamlit.

Features:
- Upload a CSV file
- Preview data
- Show basic statistics
- Draw simple charts (time-series and distributions)
"""

import io
from typing import List

import pandas as pd
import streamlit as st


def detect_datetime_columns(df: pd.DataFrame) -> List[str]:
    """Try to detect datetime-like columns."""
    datetime_cols: List[str] = []
    for col in df.columns:
        series = df[col]
        if series.dtype == "datetime64[ns]":
            datetime_cols.append(col)
            continue
        # Try parse a sample of string columns
        if series.dtype == "object":
            sample = series.dropna().astype(str).head(50)
            if sample.empty:
                continue
            try:
                pd.to_datetime(sample, errors="raise", infer_datetime_format=True)
                datetime_cols.append(col)
            except Exception:
                continue
    return datetime_cols


def main() -> None:
    st.set_page_config(
        page_title="CSV Explorer",
        page_icon="📊",
        layout="wide",
    )

    st.title("📊 CSV Explorer")
    st.write(
        "Upload a CSV file to view basic statistics and interactive charts. "
        "This app is generic and works for most tabular datasets."
    )

    # Sidebar controls
    st.sidebar.header("Upload & Settings")
    uploaded_file = st.sidebar.file_uploader(
        "Upload CSV file", type=["csv"], accept_multiple_files=False
    )

    sep_option = st.sidebar.selectbox(
        "CSV separator",
        options=[",", ";", "|", "\t"],
        format_func=lambda x: {"\t": "\\t"}.get(x, x),
        index=0,
        help="Choose the delimiter used in your CSV file.",
    )

    encoding = st.sidebar.text_input(
        "Encoding (optional)", value="", help="e.g. utf-8, gbk. Leave empty to auto-detect."
    )

    if uploaded_file is None:
        st.info("👈 Please upload a CSV file from the sidebar to get started.")
        return

    # Read CSV
    try:
        if encoding.strip():
            df = pd.read_csv(uploaded_file, sep=sep_option, encoding=encoding.strip())
        else:
            # Try utf-8 first, fall back to latin-1
            try:
                content = uploaded_file.read()
                df = pd.read_csv(io.BytesIO(content), sep=sep_option, encoding="utf-8")
            except UnicodeDecodeError:
                df = pd.read_csv(io.BytesIO(content), sep=sep_option, encoding="latin-1")
    except Exception as e:
        st.error(f"Failed to read CSV file: {e}")
        return

    st.success(f"File loaded successfully! Shape: {df.shape[0]} rows × {df.shape[1]} columns")

    # Basic info
    st.subheader("📁 Dataset Overview")

    with st.expander("Preview Data", expanded=True):
        st.write("First 10 rows:")
        st.dataframe(df.head(10), use_container_width=True)

    with st.expander("Column Info"):
        st.write("Columns and data types:")
        col_info = pd.DataFrame(
            {
                "column": df.columns,
                "dtype": df.dtypes.astype(str).values,
                "non_null_count": df.notnull().sum().values,
                "null_count": df.isnull().sum().values,
            }
        )
        st.dataframe(col_info, use_container_width=True)

    # Basic statistics for numeric columns
    numeric_cols = df.select_dtypes(include=["number"]).columns.tolist()
    if numeric_cols:
        st.subheader("📈 Basic Statistics (Numeric Columns)")
        st.dataframe(df[numeric_cols].describe().T, use_container_width=True)
    else:
        st.warning("No numeric columns detected for basic statistics.")

    # Detect datetime columns & optionally convert
    datetime_candidates = detect_datetime_columns(df)
    if datetime_candidates:
        st.sidebar.markdown("---")
        st.sidebar.subheader("Datetime Settings")
        dt_col = st.sidebar.selectbox(
            "Choose a datetime column (optional)", options=["(None)"] + datetime_candidates
        )
        if dt_col != "(None)":
            try:
                df[dt_col] = pd.to_datetime(df[dt_col], infer_datetime_format=True, errors="coerce")
                st.info(f"Column `{dt_col}` converted to datetime.")
            except Exception as e:
                st.warning(f"Failed to convert `{dt_col}` to datetime: {e}")
                dt_col = "(None)"
    else:
        dt_col = "(None)"

    st.markdown("---")
    st.subheader("📊 Charts")

    chart_type = st.selectbox(
        "Chart type",
        options=["Line (time series)", "Bar", "Histogram", "Scatter"],
        index=0,
    )

    # Common x / y selections
    all_columns = df.columns.tolist()
    numeric_or_all = numeric_cols if numeric_cols else all_columns

    if chart_type == "Line (time series)":
        if dt_col == "(None)":
            st.warning(
                "No datetime column selected. Please choose a datetime column in the sidebar, "
                "or use another chart type."
            )
        else:
            y_cols = st.multiselect(
                "Y-axis numeric columns",
                options=numeric_cols,
                default=numeric_cols[: min(3, len(numeric_cols))],
            )
            if not y_cols:
                st.warning("Please select at least one numeric column for Y-axis.")
            else:
                ts_df = df.sort_values(dt_col).set_index(dt_col)
                st.line_chart(ts_df[y_cols], use_container_width=True)

    elif chart_type == "Bar":
        x_col = st.selectbox("X-axis column", options=all_columns)
        y_col = st.selectbox("Y-axis numeric column", options=numeric_cols)
        agg_func = st.selectbox(
            "Aggregation", options=["sum", "mean", "count"], index=0
        )

        if agg_func == "sum":
            grouped = df.groupby(x_col)[y_col].sum()
        elif agg_func == "mean":
            grouped = df.groupby(x_col)[y_col].mean()
        else:
            grouped = df.groupby(x_col)[y_col].count()

        st.bar_chart(grouped, use_container_width=True)

    elif chart_type == "Histogram":
        col = st.selectbox("Numeric column", options=numeric_cols)
        bins = st.slider("Number of bins", min_value=5, max_value=100, value=30)
        st.write(f"Histogram of `{col}`")
        
        # Use Plotly for histogram (more reliable than st.bar_chart with pd.cut)
        import plotly.express as px
        
        fig = px.histogram(df, x=col, nbins=bins, title=f"Histogram of {col}")
        fig.update_layout(height=500, showlegend=False)
        st.plotly_chart(fig, use_container_width=True)

    elif chart_type == "Scatter":
        if len(numeric_cols) < 2:
            st.warning("Scatter plot requires at least two numeric columns.")
        else:
            x_col = st.selectbox("X-axis", options=numeric_cols, index=0)
            y_col = st.selectbox("Y-axis", options=numeric_cols, index=1)
            color_col = st.selectbox(
                "Color by (optional)", options=["(None)"] + all_columns, index=0
            )

            import plotly.express as px  # type: ignore

            if color_col == "(None)":
                fig = px.scatter(df, x=x_col, y=y_col)
            else:
                fig = px.scatter(df, x=x_col, y=y_col, color=color_col)
            fig.update_layout(height=500)
            st.plotly_chart(fig, use_container_width=True)


if __name__ == "__main__":
    main()


