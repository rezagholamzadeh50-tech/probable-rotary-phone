import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st

st.set_page_config(page_title="FinSight | Excel Reconciliation", page_icon="📊", layout="wide")

st.title("FinSight")
st.subheader("Excel Reconciliation MVP")
st.write(
    "Upload two Excel files, describe the reconciliation you want, choose the matching columns, "
    "and download a workbook containing matches and discrepancies."
)
st.info(
    "MVP limitation: the request text is recorded in the report, but is not yet interpreted by an AI model. "
    "Choose the key columns and comparison options below. Always review financial results before relying on them."
)

def normalize_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip().casefold()

def normalize_key_series(series):
    # Normalize whitespace/case for text keys. Preserve numeric values as normalized strings.
    def one(value):
        if pd.isna(value):
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip().casefold()
    return series.map(one)

def excel_bytes(sheets):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            safe_name = sheet_name[:31]
            frame.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for column_cells in ws.columns:
                max_len = 0
                col_letter = column_cells[0].column_letter
                for cell in column_cells[:200]:
                    try:
                        max_len = max(max_len, len(str(cell.value)) if cell.value is not None else 0)
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 42)
    output.seek(0)
    return output.getvalue()

def read_excel(upload, sheet_name):
    return pd.read_excel(upload, sheet_name=sheet_name, dtype=object)

def numeric_equal(a, b, tolerance):
    try:
        if pd.isna(a) and pd.isna(b):
            return True
        if pd.isna(a) or pd.isna(b):
            return False
        return abs(float(str(a).replace(",", "")) - float(str(b).replace(",", ""))) <= tolerance
    except (ValueError, TypeError):
        return normalize_text(a) == normalize_text(b)

def build_reconciliation(df1, df2, key1, key2, request_text, tolerance, compare_all_common):
    if key1 not in df1.columns or key2 not in df2.columns:
        raise ValueError("Selected key column was not found.")
    if df1.empty and df2.empty:
        raise ValueError("Both worksheets are empty.")

    left = df1.copy().reset_index(drop=True)
    right = df2.copy().reset_index(drop=True)
    left.insert(0, "_FinSight_Row_File1", range(2, len(left) + 2))
    right.insert(0, "_FinSight_Row_File2", range(2, len(right) + 2))

    left["_FinSight_Key"] = normalize_key_series(left[key1])
    right["_FinSight_Key"] = normalize_key_series(right[key2])

    # Pair repeated keys by occurrence order to avoid accidental many-to-many cartesian joins.
    left["_FinSight_Occurrence"] = left.groupby("_FinSight_Key", dropna=False).cumcount()
    right["_FinSight_Occurrence"] = right.groupby("_FinSight_Key", dropna=False).cumcount()

    # Empty keys are not safe matching keys; leave them unmatched using unique row-specific keys.
    left.loc[left["_FinSight_Key"] == "", "_FinSight_Key"] = (
        "__EMPTY_FILE1_ROW_" + left.loc[left["_FinSight_Key"] == "", "_FinSight_Row_File1"].astype(str)
    )
    right.loc[right["_FinSight_Key"] == "", "_FinSight_Key"] = (
        "__EMPTY_FILE2_ROW_" + right.loc[right["_FinSight_Key"] == "", "_FinSight_Row_File2"].astype(str)
    )

    merged = left.merge(
        right,
        on=["_FinSight_Key", "_FinSight_Occurrence"],
        how="outer",
        suffixes=("_file1", "_file2"),
        indicator=True,
        sort=False,
    )

    only1 = merged[merged["_merge"] == "left_only"].copy()
    only2 = merged[merged["_merge"] == "right_only"].copy()
    matched = merged[merged["_merge"] == "both"].copy()

    # Determine columns that are present in both files by exact header name, excluding selected keys.
    common = [
        c for c in df1.columns
        if c in df2.columns and c != key1 and c != key2
    ]
    if not compare_all_common:
        common = []

    difference_rows = []
    for _, row in matched.iterrows():
        for col in common:
            a = row.get(f"{col}_file1", row.get(col))
            b = row.get(f"{col}_file2", row.get(col))
            same = numeric_equal(a, b, tolerance)
            if not same:
                difference_rows.append({
                    "Key": row.get("_FinSight_Key", ""),
                    "File 1 Excel row": row.get("_FinSight_Row_File1", ""),
                    "File 2 Excel row": row.get("_FinSight_Row_File2", ""),
                    "Column": col,
                    "File 1 value": a,
                    "File 2 value": b,
                    "Difference (File 1 - File 2)": _safe_difference(a, b),
                })

    differences = pd.DataFrame(difference_rows, columns=[
        "Key", "File 1 Excel row", "File 2 Excel row", "Column",
        "File 1 value", "File 2 value", "Difference (File 1 - File 2)"
    ])

    # Convert merged data into readable output sheets.
    helper_cols = ["_FinSight_Key", "_FinSight_Occurrence", "_merge"]
    matched_out = matched.drop(columns=[c for c in helper_cols if c in matched.columns], errors="ignore")
    only1_out = only1.drop(columns=[c for c in helper_cols if c in only1.columns], errors="ignore")
    only2_out = only2.drop(columns=[c for c in helper_cols if c in only2.columns], errors="ignore")

    summary = pd.DataFrame([
        {"Metric": "Rows in File 1", "Value": len(df1)},
        {"Metric": "Rows in File 2", "Value": len(df2)},
        {"Metric": "Paired rows (by key and occurrence)", "Value": len(matched)},
        {"Metric": "Rows only in File 1", "Value": len(only1)},
        {"Metric": "Rows only in File 2", "Value": len(only2)},
        {"Metric": "Field-level differences found", "Value": len(differences)},
        {"Metric": "Matching key in File 1", "Value": key1},
        {"Metric": "Matching key in File 2", "Value": key2},
        {"Metric": "Numeric tolerance", "Value": tolerance},
        {"Metric": "Compared common columns", "Value": ", ".join(common) if common else "None"},
        {"Metric": "User request", "Value": request_text},
        {"Metric": "Generated at", "Value": datetime.now().isoformat(timespec="seconds")},
        {"Metric": "Important note", "Value": "Duplicate keys are paired in row order; verify these cases manually."},
    ])

    return summary, matched_out, only1_out, only2_out, differences

def _safe_difference(a, b):
    try:
        if pd.isna(a) or pd.isna(b):
            return None
        return float(str(a).replace(",", "")) - float(str(b).replace(",", ""))
    except (ValueError, TypeError):
        return None

with st.sidebar:
    st.header("1. Upload files")
    file1 = st.file_uploader("File 1 (Excel)", type=["xlsx"], key="file1")
    file2 = st.file_uploader("File 2 (Excel)", type=["xlsx"], key="file2")

if file1 and file2:
    xls1 = pd.ExcelFile(file1)
    xls2 = pd.ExcelFile(file2)
    c1, c2 = st.columns(2)
    with c1:
        sheet1 = st.selectbox("Worksheet in File 1", xls1.sheet_names, key="sheet1")
    with c2:
        sheet2 = st.selectbox("Worksheet in File 2", xls2.sheet_names, key="sheet2")
    df1 = read_excel(file1, sheet1)
    df2 = read_excel(file2, sheet2)

    st.write("### Preview")
    p1, p2 = st.columns(2)
    with p1:
        st.caption(f"File 1: {len(df1)} rows × {len(df1.columns)} columns")
        st.dataframe(df1.head(8), use_container_width=True)
    with p2:
        st.caption(f"File 2: {len(df2)} rows × {len(df2.columns)} columns")
        st.dataframe(df2.head(8), use_container_width=True)

    st.write("### 2. Describe the reconciliation")
    request_text = st.text_area(
        "What should FinSight check?",
        placeholder="Example: Match records by item code, compare unit prices, and list items missing from either file.",
        height=100,
    )

    st.write("### 3. Choose matching rules")
    k1, k2 = st.columns(2)
    with k1:
        key1 = st.selectbox("Matching key in File 1", list(df1.columns), key="key1")
    with k2:
        key2 = st.selectbox("Matching key in File 2", list(df2.columns), key="key2")

    compare_all_common = st.checkbox(
        "Compare columns with identical header names in both files (excluding the selected key columns)",
        value=True,
    )
    tolerance = st.number_input(
        "Numeric tolerance (for example, 0.01 allows tiny rounding differences)",
        min_value=0.0, value=0.0, step=0.01, format="%.4f"
    )

    st.warning(
        "Matching rule: key values are compared after trimming spaces and ignoring text case. "
        "Repeated keys are paired by their order in each file, which may not be correct if duplicate records are reordered. "
        "Review the Differences and unmatched sheets before using the results for accounting decisions."
    )

    if st.button("Run reconciliation", type="primary", use_container_width=True):
        if not request_text.strip():
            st.error("Please describe the reconciliation request. The text will be included in the output report.")
        else:
            try:
                with st.spinner("Reconciling files..."):
                    result = build_reconciliation(
                        df1, df2, key1, key2, request_text.strip(), float(tolerance), compare_all_common
                    )
                    summary, matched, only1, only2, differences = result
                    output = excel_bytes({
                        "Summary": summary,
                        "Matched": matched,
                        "Only_in_File1": only1,
                        "Only_in_File2": only2,
                        "Differences": differences,
                    })
                st.success("Reconciliation complete. Review the preview and download the workbook.")
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Paired rows", len(matched))
                m2.metric("Only in File 1", len(only1))
                m3.metric("Only in File 2", len(only2))
                m4.metric("Field differences", len(differences))
                st.write("#### Differences preview")
                st.dataframe(differences.head(100), use_container_width=True)
                st.download_button(
                    "Download FinSight reconciliation report (.xlsx)",
                    data=output,
                    file_name=f"FinSight_reconciliation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            except Exception as exc:
                st.error(f"Could not complete reconciliation: {exc}")
else:
    st.markdown(
        """
        ### How to use
        1. Upload two `.xlsx` files from the sidebar.
        2. Select the worksheet in each file.
        3. Describe the reconciliation request.
        4. Choose the matching key column in each file.
        5. Run reconciliation and download the report.

        **MVP scope:** deterministic key matching and comparison of columns with identical headers.
        Natural-language AI interpretation, login, subscriptions, and persistent cloud storage are not included yet.
        """
    )
