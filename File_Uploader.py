import io
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st


st.set_page_config(page_title="Hotplate RCF/REF Extractor", layout="wide")


def parse_filename(filename: str) -> Tuple[str, Optional[int], Optional[str]]:
    stem = Path(filename).stem.strip()

    test_family = None
    if re.search(r'[_\-\s]RET[_\-\s]', f" {stem} ", flags=re.IGNORECASE):
        test_family = "RET"
    elif re.search(r'[_\-\s]RCT[_\-\s]', f" {stem} ", flags=re.IGNORECASE):
        test_family = "RCT"

    m = re.match(r"^(.*?)_(RET|RCT)_(\d+)_([0-9]{8})(?:.*)?$", stem, flags=re.IGNORECASE)
    if m:
        fabric_name = m.group(1).strip(" _-")
        replicate = int(m.group(3))
        test_family = m.group(2).upper()
        return fabric_name, replicate, test_family

    m2 = re.match(r"^(.*?)(?:_(RET|RCT))?(?:_(\d+))?(?:_[0-9]{8})?(?:.*)?$", stem, flags=re.IGNORECASE)
    fabric_name = (m2.group(1) if m2 else stem).strip(" _-")
    replicate = int(m2.group(3)) if (m2 and m2.group(3)) else None
    if m2 and m2.group(2):
        test_family = m2.group(2).upper()

    return fabric_name or stem, replicate, test_family


def parse_report_text(text: str) -> Dict[str, Optional[float]]:
    results = {"REF": None, "RCF": None, "RCT": None, "RET": None}
    in_results = False

    for raw_line in text.splitlines():
        line = raw_line.strip().lstrip("\ufeff")
        if not line:
            continue

        if line == "Results":
            in_results = True
            continue

        if in_results:
            if line.startswith("Thermal Zones"):
                break

            parts = [p.strip() for p in line.split(",")]
            if len(parts) < 3:
                continue

            label = parts[0].upper()
            avg_str = parts[2]

            if label in results:
                try:
                    results[label] = float(avg_str)
                except Exception:
                    pass

    return results


def choose_metric(extracted: Dict[str, Optional[float]], preference: str) -> Tuple[Optional[str], Optional[float]]:
    if preference == "REF only":
        return ("REF", extracted.get("REF"))
    if preference == "RCF only":
        return ("RCF", extracted.get("RCF"))
    if preference == "RCT only":
        return ("RCT", extracted.get("RCT"))

    for metric in ["REF", "RCF", "RCT", "RET"]:
        if extracted.get(metric) is not None:
            return metric, extracted.get(metric)

    return None, None


def build_long_table(uploaded_files, preference: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    parsed_rows: List[Dict] = []
    error_rows: List[Dict] = []

    for file in uploaded_files:
        try:
            raw = file.getvalue()
            text = raw.decode("utf-8-sig", errors="replace")

            fabric_name, replicate, test_family = parse_filename(file.name)
            extracted = parse_report_text(text)
            metric_name, metric_value = choose_metric(extracted, preference)

            parsed_rows.append(
                {
                    "filename": file.name,
                    "fabric_name": fabric_name,
                    "replicate": replicate,
                    "test_family": test_family,
                    "metric": metric_name,
                    "value": metric_value,
                    "REF": extracted.get("REF"),
                    "RCF": extracted.get("RCF"),
                    "RCT": extracted.get("RCT"),
                    "RET": extracted.get("RET"),
                }
            )
        except Exception as e:
            error_rows.append({"filename": file.name, "error": str(e)})

    parsed_df = pd.DataFrame(parsed_rows)
    errors_df = pd.DataFrame(error_rows)
    return parsed_df, errors_df


def build_summary_table(parsed_df: pd.DataFrame) -> pd.DataFrame:
    if parsed_df.empty:
        return pd.DataFrame()

    working = parsed_df.copy()

    working["replicate_filled"] = working["replicate"]
    for (fabric, metric), idx in working.groupby(["fabric_name", "metric"]).groups.items():
        sub = working.loc[list(idx)].sort_values("filename").copy()
        missing_mask = sub["replicate_filled"].isna()
        if missing_mask.any():
            available = set(int(x) for x in sub["replicate_filled"].dropna().tolist())
            candidate = 1
            fills = []
            for _ in range(missing_mask.sum()):
                while candidate in available:
                    candidate += 1
                fills.append(candidate)
                available.add(candidate)
                candidate += 1
            sub.loc[missing_mask, "replicate_filled"] = fills
            working.loc[sub.index, "replicate_filled"] = sub["replicate_filled"]

    working["replicate_filled"] = working["replicate_filled"].astype("Int64")

    pivot = (
        working.pivot_table(
            index=["fabric_name", "metric"],
            columns="replicate_filled",
            values="value",
            aggfunc="first",
        )
        .reset_index()
    )

    pivot.columns = [f"value_{col}" if isinstance(col, int) else col for col in pivot.columns]

    final_rows = []
    for _, row in pivot.iterrows():
        metric = row["metric"]
        out = {"fabric_name": row["fabric_name"], "metric": metric}
        for col in pivot.columns:
            if col.startswith("value_"):
                rep_no = col.split("_")[1]
                out[f"{metric}_{rep_no}"] = row[col]
        final_rows.append(out)

    final_df = pd.DataFrame(final_rows)

    summary = final_df.groupby("fabric_name", dropna=False).first(numeric_only=False).reset_index()

    desired_front = ["fabric_name"]
    remaining = [c for c in summary.columns if c not in desired_front]
    summary = summary[desired_front + sorted(remaining)]
    return summary


def to_excel_bytes(summary_df, parsed_df, errors_df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        parsed_df.to_excel(writer, index=False, sheet_name="Parsed_Long")
        if not errors_df.empty:
            errors_df.to_excel(writer, index=False, sheet_name="Errors")
    output.seek(0)
    return output.getvalue()


# ---------------- UI ---------------- #

st.title("Hotplate RCF / REF Extractor")

uploaded_files = st.file_uploader(
    "Upload hotplate CSV reports",
    type=["csv"],
    accept_multiple_files=True,
)

preference = st.selectbox(
    "Metric selection",
    ["Auto", "REF only", "RCF only", "RCT only"],
)

if uploaded_files:
    parsed_df, errors_df = build_long_table(uploaded_files, preference)
    summary_df = build_summary_table(parsed_df)

    st.subheader("Summary")
    st.dataframe(summary_df)

    st.subheader("Raw Parsed Data")
    st.dataframe(parsed_df)

    excel_bytes = to_excel_bytes(summary_df, parsed_df, errors_df)

    st.download_button(
        "Download Excel",
        data=excel_bytes,
        file_name="hotplate_results.xlsx",
    )