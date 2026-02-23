import io
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st


APP_DIR = Path(__file__).resolve().parent
BUNDLED_FILE_PATH = APP_DIR / "data" / "QUALITY DATA (30.10.25) modified.xlsx"
DEFAULT_FILE_PATH = str(BUNDLED_FILE_PATH) if BUNDLED_FILE_PATH.exists() else ""

EXPECTED_COLUMNS = [
    "NAME OF ICU",
    "MONTH",
    "TOTAL PATIENT",
    "TOTAL ADMISSION FROM ED",
    "TRANS-IN",
    "TRANS-OUT",
    "DEATH",
    "DISCHARGE",
    "DAMA",
    "REMAINING PATIENT",
    "BLOOD_SENT",
    "BLOOD_POSITIVE",
    "BLOOD_POSITIVE_PCT",
    "URINE_SENT",
    "URINE_POSITIVE",
    "URINE_POSITIVE_PCT",
    "TRACHEAL_SENT",
    "TRACHEAL_POSITIVE",
    "TRACHEAL_POSITIVE_PCT",
    "OTHER_SENT",
    "OTHER_POSITIVE",
    "OTHER_POSITIVE_PCT",
    "VAP",
    "HAP",
    "CLABSI",
    "CAUTI",
    "RE-ADM",
    "RE-INTU",
    "SELF-EXT",
    "OTHER ERROR",
    "SMR (DEATH)",
    "TRACHEOSTOMY",
    "TRACHEOSTOMY_COMPL",
    "CENTRAL LINE",
    "CENTRAL LINE_COMPL",
    "ARTERIAL LINE",
    "ARTERIAL LINE_COMPL",
    "INTUBATION",
    "INTUBATION_COMPL",
    "HD LINE",
    "HD LINE_COMPL",
    "BRONCHOSCOPY",
    "BRONCHOSCOPY_COMPL",
    "ENDOSCOPY/ COLONSCOPY",
    "ENDOSCOPY/ COLONSCOPY_COMPL",
    "CSF STUDY",
    "CSF STUDY_COMPL",
    "PLEURAL TAPPING",
    "PLEURAL TAPPING_COMPL",
    "ASCITES TAPPING",
    "ASCITES TAPPING_COMPL",
    "ICD",
    "ICD_COMPL",
    "CT SCAN",
    "CT SCAN_COMPL",
    "MRI",
    "MRI_COMPL",
    "EEG",
    "EEG_COMPL",
    "NCS",
    "NCS_COMPL",
]

TREND_METRICS = {
    "Total Patients": "TOTAL PATIENT",
    "Admissions From ED": "TOTAL ADMISSION FROM ED",
    "Deaths": "DEATH",
    "Discharges": "DISCHARGE",
    "DAMA": "DAMA",
    "VAP": "VAP",
    "HAP": "HAP",
    "CLABSI": "CLABSI",
    "CAUTI": "CAUTI",
}

INDICATOR_COLUMNS = [
    "VAP",
    "HAP",
    "CLABSI",
    "CAUTI",
    "RE-ADM",
    "RE-INTU",
    "SELF-EXT",
    "OTHER ERROR",
]

PROCEDURE_COLUMNS = [
    "TRACHEOSTOMY",
    "CENTRAL LINE",
    "ARTERIAL LINE",
    "INTUBATION",
    "HD LINE",
    "BRONCHOSCOPY",
    "ENDOSCOPY/ COLONSCOPY",
    "CSF STUDY",
    "PLEURAL TAPPING",
    "ASCITES TAPPING",
    "ICD",
    "CT SCAN",
    "MRI",
    "EEG",
    "NCS",
]

PROCEDURE_COMPL_COLUMNS = [f"{col}_COMPL" for col in PROCEDURE_COLUMNS]


def _fmt_num(value: float) -> str:
    return f"{value:,.0f}"


def _fmt_pct(value: float) -> str:
    return "-" if pd.isna(value) else f"{value:.2f}%"


def _as_excel_source(uploaded_bytes: Optional[bytes], local_path: str):
    if uploaded_bytes is not None:
        return io.BytesIO(uploaded_bytes)
    return local_path


def get_sheet_names(uploaded_bytes: Optional[bytes], local_path: str) -> list[str]:
    excel_source = _as_excel_source(uploaded_bytes, local_path)
    return pd.ExcelFile(excel_source).sheet_names


def load_icu_data(uploaded_bytes: Optional[bytes], local_path: str, sheet_name: str) -> pd.DataFrame:
    excel_source = _as_excel_source(uploaded_bytes, local_path)
    raw = pd.read_excel(excel_source, sheet_name=sheet_name, header=None)
    if raw.shape[0] < 3:
        raise ValueError("Selected sheet does not contain expected header rows.")

    raw = raw.iloc[:, : len(EXPECTED_COLUMNS)].copy()
    raw.columns = EXPECTED_COLUMNS[: raw.shape[1]]
    df = raw.iloc[2:].copy()
    df = df.dropna(how="all")

    for col in EXPECTED_COLUMNS:
        if col not in df.columns:
            df[col] = np.nan
    df = df[EXPECTED_COLUMNS]

    icu_marker = df["NAME OF ICU"].astype(str).str.strip().str.upper()
    month_marker = df["MONTH"].astype(str).str.strip().str.upper()
    df = df[(icu_marker != "NAME OF ICU") & (month_marker != "MONTH")]

    df["NAME OF ICU"] = df["NAME OF ICU"].replace("", np.nan).ffill()
    df["NAME OF ICU"] = df["NAME OF ICU"].astype(str).str.strip()
    df = df[df["NAME OF ICU"].notna() & (df["NAME OF ICU"] != "")]

    month_serial = pd.to_numeric(df["MONTH"], errors="coerce")
    month_from_serial = pd.to_datetime(month_serial, unit="D", origin="1899-12-30", errors="coerce")
    month_from_text = pd.to_datetime(df["MONTH"], errors="coerce", dayfirst=True)
    df["MONTH_DATE"] = month_from_serial.fillna(month_from_text)
    df = df[df["MONTH_DATE"].notna()].copy()
    df["MONTH_DATE"] = df["MONTH_DATE"].dt.to_period("M").dt.to_timestamp()
    df["MONTH_LABEL"] = df["MONTH_DATE"].dt.strftime("%b %Y")

    numeric_cols = [c for c in EXPECTED_COLUMNS if c not in {"NAME OF ICU", "MONTH"}]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["DEATH_RATE_PCT"] = np.where(
        df["TOTAL PATIENT"] > 0,
        (df["DEATH"] / df["TOTAL PATIENT"]) * 100,
        np.nan,
    )

    for prefix in ("BLOOD", "URINE", "TRACHEAL", "OTHER"):
        sent_col = f"{prefix}_SENT"
        pos_col = f"{prefix}_POSITIVE"
        pct_col = f"{prefix}_CALC_PCT"
        df[pct_col] = np.where(df[sent_col] > 0, (df[pos_col] / df[sent_col]) * 100, np.nan)

    df["TOTAL_PROCEDURES"] = df[PROCEDURE_COLUMNS].sum(axis=1)
    df["TOTAL_PROCEDURE_COMPLICATIONS"] = df[PROCEDURE_COMPL_COLUMNS].sum(axis=1)
    df["PROCEDURE_COMPL_RATE_PCT"] = np.where(
        df["TOTAL_PROCEDURES"] > 0,
        (df["TOTAL_PROCEDURE_COMPLICATIONS"] / df["TOTAL_PROCEDURES"]) * 100,
        np.nan,
    )

    return df.sort_values(["MONTH_DATE", "NAME OF ICU"]).reset_index(drop=True)


def _filter_by_month_range(df: pd.DataFrame, date_range) -> pd.DataFrame:
    start_date, end_date = date_range
    return df[
        (df["MONTH_DATE"].dt.date >= start_date) & (df["MONTH_DATE"].dt.date <= end_date)
    ].copy()


def _culture_rate(df: pd.DataFrame, sent_col: str, positive_col: str) -> float:
    total_sent = df[sent_col].sum()
    if total_sent <= 0:
        return np.nan
    return (df[positive_col].sum() / total_sent) * 100


def render_overall_dashboard(data: pd.DataFrame, date_range, icu_options) -> None:
    icu_dropdown_options = ["All ICUs"] + icu_options
    selected_icu = st.sidebar.selectbox("ICU", options=icu_dropdown_options, index=0, key="overview_icu")

    filtered = _filter_by_month_range(data, date_range)
    if selected_icu != "All ICUs":
        filtered = filtered[filtered["NAME OF ICU"] == selected_icu].copy()

    if filtered.empty:
        st.warning("No data matches the current filter selection.")
        return

    summary_note = (
        f"Rows: {len(filtered):,} | ICUs: {filtered['NAME OF ICU'].nunique()} | "
        f"Period: {filtered['MONTH_DATE'].min():%b %Y} to {filtered['MONTH_DATE'].max():%b %Y}"
    )
    st.caption(summary_note)

    total_patients = filtered["TOTAL PATIENT"].sum()
    admissions_ed = filtered["TOTAL ADMISSION FROM ED"].sum()
    deaths = filtered["DEATH"].sum()
    death_rate = np.nan if total_patients == 0 else (deaths / total_patients) * 100
    avg_smr = filtered["SMR (DEATH)"].replace(0, np.nan).mean()

    total_procedures = filtered["TOTAL_PROCEDURES"].sum()
    total_proc_compl = filtered["TOTAL_PROCEDURE_COMPLICATIONS"].sum()
    proc_rate = np.nan if total_procedures == 0 else (total_proc_compl / total_procedures) * 100

    kpi_cols = st.columns(6)
    kpi_cols[0].metric("Total Patients", _fmt_num(total_patients))
    kpi_cols[1].metric("Admissions From ED", _fmt_num(admissions_ed))
    kpi_cols[2].metric("Deaths", _fmt_num(deaths), delta=_fmt_pct(death_rate))
    kpi_cols[3].metric("Discharges", _fmt_num(filtered["DISCHARGE"].sum()))
    kpi_cols[4].metric("Avg SMR", "-" if pd.isna(avg_smr) else f"{avg_smr:.2f}")
    kpi_cols[5].metric("Procedure Complication Rate", _fmt_pct(proc_rate))

    culture_cols = st.columns(4)
    culture_cols[0].metric(
        "Blood Culture Positivity",
        _fmt_pct(_culture_rate(filtered, "BLOOD_SENT", "BLOOD_POSITIVE")),
    )
    culture_cols[1].metric(
        "Urine Culture Positivity",
        _fmt_pct(_culture_rate(filtered, "URINE_SENT", "URINE_POSITIVE")),
    )
    culture_cols[2].metric(
        "Tracheal Culture Positivity",
        _fmt_pct(_culture_rate(filtered, "TRACHEAL_SENT", "TRACHEAL_POSITIVE")),
    )
    culture_cols[3].metric(
        "Other Culture Positivity",
        _fmt_pct(_culture_rate(filtered, "OTHER_SENT", "OTHER_POSITIVE")),
    )

    st.subheader("Monthly ICU Trend")
    metric_label = st.selectbox("Trend Metric", options=list(TREND_METRICS.keys()), index=0, key="overview_metric")
    metric_col = TREND_METRICS[metric_label]
    trend = filtered.groupby(["MONTH_DATE", "NAME OF ICU"], as_index=False)[metric_col].sum()
    fig_trend = px.line(
        trend,
        x="MONTH_DATE",
        y=metric_col,
        color="NAME OF ICU",
        markers=True,
        labels={"MONTH_DATE": "Month", metric_col: metric_label, "NAME OF ICU": "ICU"},
    )
    fig_trend.update_layout(legend_title_text="ICU")
    st.plotly_chart(fig_trend, use_container_width=True)

    icu_summary = (
        filtered.groupby("NAME OF ICU", as_index=False)
        .agg(
            {
                "TOTAL PATIENT": "sum",
                "DEATH": "sum",
                "DISCHARGE": "sum",
                "DAMA": "sum",
                "SMR (DEATH)": "mean",
            }
        )
        .fillna(0)
    )
    icu_summary["DEATH_RATE_PCT"] = np.where(
        icu_summary["TOTAL PATIENT"] > 0,
        (icu_summary["DEATH"] / icu_summary["TOTAL PATIENT"]) * 100,
        np.nan,
    )

    left_col, right_col = st.columns(2)

    with left_col:
        st.subheader("Death Rate by ICU")
        fig_death = px.bar(
            icu_summary.sort_values("DEATH_RATE_PCT", ascending=False),
            x="NAME OF ICU",
            y="DEATH_RATE_PCT",
            text_auto=".2f",
            labels={"NAME OF ICU": "ICU", "DEATH_RATE_PCT": "Death Rate (%)"},
        )
        fig_death.update_traces(textposition="outside")
        st.plotly_chart(fig_death, use_container_width=True)

    with right_col:
        st.subheader("Indicator Burden Heatmap")
        indicator_matrix = filtered.groupby("NAME OF ICU")[INDICATOR_COLUMNS].sum()
        fig_heatmap = px.imshow(
            indicator_matrix,
            text_auto=True,
            aspect="auto",
            color_continuous_scale="YlOrRd",
            labels={"x": "Indicator", "y": "ICU", "color": "Count"},
        )
        st.plotly_chart(fig_heatmap, use_container_width=True)

    st.subheader("Procedure Complication Rate by ICU")
    proc_summary = filtered.groupby("NAME OF ICU")[PROCEDURE_COLUMNS + PROCEDURE_COMPL_COLUMNS].sum()
    proc_summary["TOTAL_PROCEDURES"] = proc_summary[PROCEDURE_COLUMNS].sum(axis=1)
    proc_summary["TOTAL_COMPLICATIONS"] = proc_summary[PROCEDURE_COMPL_COLUMNS].sum(axis=1)
    proc_summary["COMPLICATION_RATE_PCT"] = np.where(
        proc_summary["TOTAL_PROCEDURES"] > 0,
        (proc_summary["TOTAL_COMPLICATIONS"] / proc_summary["TOTAL_PROCEDURES"]) * 100,
        np.nan,
    )
    proc_plot = proc_summary.reset_index().sort_values("COMPLICATION_RATE_PCT", ascending=False)
    fig_proc = px.bar(
        proc_plot,
        x="NAME OF ICU",
        y="COMPLICATION_RATE_PCT",
        text_auto=".2f",
        labels={"NAME OF ICU": "ICU", "COMPLICATION_RATE_PCT": "Complication Rate (%)"},
    )
    fig_proc.update_traces(textposition="outside")
    st.plotly_chart(fig_proc, use_container_width=True)

    st.subheader("ICU Ranking Table")
    rank_table = icu_summary.sort_values("DEATH_RATE_PCT", ascending=False)
    rank_table = rank_table.rename(columns={"SMR (DEATH)": "AVG SMR"})
    st.dataframe(rank_table, use_container_width=True)

    st.download_button(
        label="Download Filtered Data (CSV)",
        data=filtered.to_csv(index=False).encode("utf-8"),
        file_name="icu_dashboard_filtered_data.csv",
        mime="text/csv",
    )


def render_individual_icu_page(data: pd.DataFrame, date_range, icu_options) -> None:
    selected_icu = st.sidebar.selectbox("ICU", options=icu_options, index=0, key="individual_icu")
    filtered = _filter_by_month_range(data, date_range)
    icu_data = filtered[filtered["NAME OF ICU"] == selected_icu].copy()

    if icu_data.empty:
        st.warning("No data available for the selected ICU and month range.")
        return

    st.subheader(f"{selected_icu} Monthly Breakdown Dashboard")
    st.caption(
        f"Months: {icu_data['MONTH_DATE'].min():%b %Y} to {icu_data['MONTH_DATE'].max():%b %Y} | Rows: {len(icu_data):,}"
    )

    total_patients = icu_data["TOTAL PATIENT"].sum()
    deaths = icu_data["DEATH"].sum()
    death_rate = np.nan if total_patients == 0 else (deaths / total_patients) * 100
    avg_smr = icu_data["SMR (DEATH)"].replace(0, np.nan).mean()
    total_procedures = icu_data["TOTAL_PROCEDURES"].sum()
    total_proc_compl = icu_data["TOTAL_PROCEDURE_COMPLICATIONS"].sum()
    proc_rate = np.nan if total_procedures == 0 else (total_proc_compl / total_procedures) * 100

    kpi_cols = st.columns(6)
    kpi_cols[0].metric("Total Patients", _fmt_num(total_patients))
    kpi_cols[1].metric("Admissions From ED", _fmt_num(icu_data["TOTAL ADMISSION FROM ED"].sum()))
    kpi_cols[2].metric("Deaths", _fmt_num(deaths), delta=_fmt_pct(death_rate))
    kpi_cols[3].metric("Discharges", _fmt_num(icu_data["DISCHARGE"].sum()))
    kpi_cols[4].metric("Avg SMR", "-" if pd.isna(avg_smr) else f"{avg_smr:.2f}")
    kpi_cols[5].metric("Procedure Complication Rate", _fmt_pct(proc_rate))

    monthly = (
        icu_data.groupby("MONTH_DATE", as_index=False)
        .agg(
            {
                "TOTAL PATIENT": "sum",
                "TOTAL ADMISSION FROM ED": "sum",
                "DEATH": "sum",
                "DISCHARGE": "sum",
                "DAMA": "sum",
                "SMR (DEATH)": "mean",
                "VAP": "sum",
                "HAP": "sum",
                "CLABSI": "sum",
                "CAUTI": "sum",
                "BLOOD_SENT": "sum",
                "BLOOD_POSITIVE": "sum",
                "URINE_SENT": "sum",
                "URINE_POSITIVE": "sum",
                "TRACHEAL_SENT": "sum",
                "TRACHEAL_POSITIVE": "sum",
                "OTHER_SENT": "sum",
                "OTHER_POSITIVE": "sum",
                "TOTAL_PROCEDURES": "sum",
                "TOTAL_PROCEDURE_COMPLICATIONS": "sum",
                "RE-ADM": "sum",
                "RE-INTU": "sum",
                "SELF-EXT": "sum",
                "OTHER ERROR": "sum",
            }
        )
        .sort_values("MONTH_DATE")
    )

    monthly["MONTH_LABEL"] = monthly["MONTH_DATE"].dt.strftime("%b %Y")
    monthly["DEATH_RATE_PCT"] = np.where(
        monthly["TOTAL PATIENT"] > 0,
        (monthly["DEATH"] / monthly["TOTAL PATIENT"]) * 100,
        np.nan,
    )
    monthly["PROCEDURE_COMPL_RATE_PCT"] = np.where(
        monthly["TOTAL_PROCEDURES"] > 0,
        (monthly["TOTAL_PROCEDURE_COMPLICATIONS"] / monthly["TOTAL_PROCEDURES"]) * 100,
        np.nan,
    )
    monthly["BLOOD_POS_RATE_PCT"] = np.where(
        monthly["BLOOD_SENT"] > 0,
        (monthly["BLOOD_POSITIVE"] / monthly["BLOOD_SENT"]) * 100,
        np.nan,
    )
    monthly["URINE_POS_RATE_PCT"] = np.where(
        monthly["URINE_SENT"] > 0,
        (monthly["URINE_POSITIVE"] / monthly["URINE_SENT"]) * 100,
        np.nan,
    )
    monthly["TRACHEAL_POS_RATE_PCT"] = np.where(
        monthly["TRACHEAL_SENT"] > 0,
        (monthly["TRACHEAL_POSITIVE"] / monthly["TRACHEAL_SENT"]) * 100,
        np.nan,
    )
    monthly["OTHER_POS_RATE_PCT"] = np.where(
        monthly["OTHER_SENT"] > 0,
        (monthly["OTHER_POSITIVE"] / monthly["OTHER_SENT"]) * 100,
        np.nan,
    )

    st.subheader("Monthly Trend")
    monthly_trend_options = {
        "Total Patients": "TOTAL PATIENT",
        "Admissions From ED": "TOTAL ADMISSION FROM ED",
        "Deaths": "DEATH",
        "Discharges": "DISCHARGE",
        "DAMA": "DAMA",
        "Death Rate (%)": "DEATH_RATE_PCT",
        "Procedure Complication Rate (%)": "PROCEDURE_COMPL_RATE_PCT",
        "SMR (DEATH)": "SMR (DEATH)",
        "VAP": "VAP",
        "HAP": "HAP",
        "CLABSI": "CLABSI",
        "CAUTI": "CAUTI",
    }
    monthly_metric_label = st.selectbox(
        "Monthly Metric",
        options=list(monthly_trend_options.keys()),
        index=0,
        key="individual_metric",
    )
    monthly_metric_col = monthly_trend_options[monthly_metric_label]
    fig_monthly = px.line(
        monthly,
        x="MONTH_DATE",
        y=monthly_metric_col,
        markers=True,
        labels={"MONTH_DATE": "Month", monthly_metric_col: monthly_metric_label},
    )
    st.plotly_chart(fig_monthly, use_container_width=True)

    left_col, right_col = st.columns(2)

    with left_col:
        st.subheader("Monthly Indicator Heatmap")
        month_indicator_matrix = monthly.set_index("MONTH_LABEL")[INDICATOR_COLUMNS]
        fig_indicator = px.imshow(
            month_indicator_matrix.T,
            text_auto=True,
            aspect="auto",
            color_continuous_scale="YlGnBu",
            labels={"x": "Month", "y": "Indicator", "color": "Count"},
        )
        st.plotly_chart(fig_indicator, use_container_width=True)

    with right_col:
        st.subheader("Monthly Culture Positivity (%)")
        culture_plot = monthly[
            ["MONTH_DATE", "BLOOD_POS_RATE_PCT", "URINE_POS_RATE_PCT", "TRACHEAL_POS_RATE_PCT", "OTHER_POS_RATE_PCT"]
        ].melt(
            id_vars=["MONTH_DATE"],
            var_name="Culture",
            value_name="Positivity (%)",
        )
        fig_culture = px.line(
            culture_plot,
            x="MONTH_DATE",
            y="Positivity (%)",
            color="Culture",
            markers=True,
            labels={"MONTH_DATE": "Month"},
        )
        st.plotly_chart(fig_culture, use_container_width=True)

    st.subheader("Monthly Breakdown Table")
    monthly_table = monthly[
        [
            "MONTH_LABEL",
            "TOTAL PATIENT",
            "TOTAL ADMISSION FROM ED",
            "DEATH",
            "DEATH_RATE_PCT",
            "DISCHARGE",
            "DAMA",
            "SMR (DEATH)",
            "VAP",
            "HAP",
            "CLABSI",
            "CAUTI",
            "RE-ADM",
            "RE-INTU",
            "SELF-EXT",
            "OTHER ERROR",
            "TOTAL_PROCEDURES",
            "TOTAL_PROCEDURE_COMPLICATIONS",
            "PROCEDURE_COMPL_RATE_PCT",
            "BLOOD_POS_RATE_PCT",
            "URINE_POS_RATE_PCT",
            "TRACHEAL_POS_RATE_PCT",
            "OTHER_POS_RATE_PCT",
        ]
    ].copy()
    st.dataframe(monthly_table, use_container_width=True)

    st.download_button(
        label="Download ICU Monthly Breakdown (CSV)",
        data=monthly.to_csv(index=False).encode("utf-8"),
        file_name=f"{selected_icu.lower().replace(' ', '_')}_monthly_breakdown.csv",
        mime="text/csv",
    )


def main() -> None:
    st.set_page_config(page_title="ICU Quality Dashboard", layout="wide")
    st.title("ICU-Wise Quality Dashboard")
    st.caption("Built for: QUALITY DATA (30.10.25) modified.xlsx")

    st.sidebar.header("Data Source")
    uploaded = st.sidebar.file_uploader("Upload ICU Excel file", type=["xlsx"])
    path_value = st.sidebar.text_input("Or use local file path", value=DEFAULT_FILE_PATH)
    uploaded_bytes = uploaded.getvalue() if uploaded else None

    if uploaded_bytes is None and (not path_value or not Path(path_value).exists()):
        st.error("Provide a valid Excel file by upload or local path.")
        st.stop()

    try:
        sheet_names = get_sheet_names(uploaded_bytes, path_value)
    except Exception as exc:
        st.error(f"Could not read workbook: {exc}")
        st.stop()

    selected_sheet = st.sidebar.selectbox("Sheet", options=sheet_names, index=0)

    try:
        data = load_icu_data(uploaded_bytes, path_value, selected_sheet)
    except Exception as exc:
        st.error(f"Could not parse the selected sheet: {exc}")
        st.stop()

    if data.empty:
        st.warning("No valid rows found after cleaning the selected sheet.")
        st.stop()

    icu_options = sorted(data["NAME OF ICU"].dropna().unique().tolist())
    min_month = data["MONTH_DATE"].min().date()
    max_month = data["MONTH_DATE"].max().date()

    st.sidebar.header("Page")
    selected_page = st.sidebar.radio(
        "Navigate",
        options=["Overall Dashboard", "Individual ICU Monthly"],
        index=0,
    )

    st.sidebar.header("Filters")
    date_range = st.sidebar.slider(
        "Month Range",
        min_value=min_month,
        max_value=max_month,
        value=(min_month, max_month),
        format="MMM YYYY",
    )

    if selected_page == "Overall Dashboard":
        render_overall_dashboard(data, date_range, icu_options)
    else:
        render_individual_icu_page(data, date_range, icu_options)


if __name__ == "__main__":
    main()
