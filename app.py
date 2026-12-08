import io
import math
import os
import re
import time
from typing import List, Optional

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # PyMuPDF fallback

import openpyxl
import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

# ---------------------------------------------------------------------------
# Page Configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Pharma Log PDF to Excel Extractor",
    page_icon="📋",
    layout="wide",
)

# ===========================================================================
# SCHEMAS & PROMPTS
# ===========================================================================

# --- 1. Temperature Log (MKT) ---
class DailyRecord(BaseModel):
    date: str = Field(description="Date in DD/MM/YY format (e.g., '01/05/26').")
    min_temp_c: Optional[float] = Field(
        None,
        description="Day Minimum Temp (°C) as a float (convert hyphens like '27-1' to 27.1).",
    )
    max_temp_c: Optional[float] = Field(
        None,
        description="Day Maximum Temp (°C) as a float (convert hyphens like '33-2' to 33.2).",
    )
    needs_review: bool = Field(
        False,
        description="True if handwriting is faint, overwritten, ambiguous, or missing.",
    )
    note: str = Field(
        "",
        description="Brief reason if needs_review is True; otherwise empty string.",
    )


class PageExtraction(BaseModel):
    page_records: List[DailyRecord]


TEMP_EXTRACTION_PROMPT = """
You are extracting handwritten temperature monitoring log data from a pharmaceutical storage room daily record.
For every filled daily row in the table on this page, extract:
1. Date (format strictly as DD/MM/YY)
2. Day Minimum Temp. (°C) — NOT the 'Current Temp (°C)' column
3. Day Maximum Temp. (°C) — NOT the 'Current Temp (°C)' column

Rules:
- Ignore the Signature / Sign & Date column and ignore Relative Humidity (%) columns.
- Ignore empty rows or rows marked 'NA'.
- Handwritten decimal points often look like dashes or commas (e.g., '32-4' or '32,4' means 32.4). Convert them to valid decimal numbers.
- Ensure Day Minimum Temp is less than Day Maximum Temp. If a digit looks distorted (e.g., '82.2' instead of '32.2'), infer the realistic reading based on the surrounding rows and set needs_review=True with an explanation in 'note'.
- Return every valid row in chronological order.
"""

# --- 2. Equipment Usage Log (QA031/F01) ---
class EquipmentUsageRecord(BaseModel):
    s_no: Optional[int] = Field(None, description="Serial number (S. No.) from the leftmost column.")
    batch_no: str = Field("", description="Batch No. (BPR/ECR). Leave empty string if blank.")
    description: str = Field(
        "",
        description="Clean, readable Description of Utilization (e.g., 'Process', 'Batch to Batch cleaning', 'Idle cleaning (20 Lts methanol used)', 'Preventive Maintenance (Q)').",
    )
    from_date: str = Field("", description="From Date strictly in DD/MM/YY format.")
    from_time: str = Field("", description="From Time strictly in 24-hour HH:MM format.")
    to_date: str = Field("", description="To Date strictly in DD/MM/YY format.")
    to_time: str = Field("", description="To Time strictly in 24-hour HH:MM format.")
    needs_review: bool = Field(False, description="True if handwriting is faint, overwritten, or ambiguous.")
    note: str = Field("", description="Brief reason if needs_review is True; otherwise empty string.")


class EquipmentPageExtraction(BaseModel):
    equipment_number: str = Field("", description="Equipment Number printed/written in the header (e.g., 'SSMM-103').")
    location: str = Field("", description="Location printed/written in the header (e.g., 'PB-1').")
    records: List[EquipmentUsageRecord]


EQUIP_EXTRACTION_PROMPT = """
You are extracting handwritten equipment utilization log data from a pharmaceutical Equipment Log (e.g., QA031/F01).
First, read the header fields:
- Equipment Number (e.g., SSMM-103)
- Location (e.g., PB-1)

Then, for every filled row in the table on this page, extract:
1. S. No. (integer)
2. Batch No. (BPR/ECR) — leave empty "" for cleaning/maintenance rows that have no batch number.
3. Description of Utilization — transcribe cleanly (e.g., "Idle cleaning (20 Lts methanol used)", "Process", "Batch to Batch cleaning", "Equipment General cleaning", "Preventive Maintenance (Q)"). Omit leading checkmarks/slashes like "U/" or "/".
4. From Date (DD/MM/YY) and From Time (24-hour HH:MM)
5. To Date (DD/MM/YY) and To Time (24-hour HH:MM)

Rules:
- Ignore the 'Performed by' and 'Checked by' signature/date columns.
- Ignore empty rows or rows marked 'NA'.
- Verify that To Date & Time is after From Date & Time. If a handwritten digit is unclear, infer the most likely value from surrounding rows and set needs_review=True with an explanation in 'note'.
- Return rows in exact S. No. order.
"""


# ===========================================================================
# SHARED API CALL WITH RETRY
# ===========================================================================
def extract_with_retry(
    client: genai.Client,
    model_name: str,
    img_bytes: bytes,
    prompt: str,
    schema,
    max_retries: int = 3,
):
    """Call Gemini Vision API with automatic retry for 429/503 transient errors."""
    last_err = None
    for attempt in range(1, max_retries + 1):
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=[
                    types.Part.from_bytes(data=img_bytes, mime_type="image/png"),
                    prompt,
                ],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=schema,
                    temperature=0.0,
                ),
            )
            return schema.model_validate_json(response.text)
        except Exception as e:
            last_err = e
            err_str = str(e)
            if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                wait_sec = 20 * attempt
            elif "503" in err_str or "UNAVAILABLE" in err_str:
                wait_sec = 5 * attempt
            else:
                raise e
            if attempt < max_retries:
                time.sleep(wait_sec)
    raise last_err


# ===========================================================================
# TEMPERATURE LOG HELPERS
# ===========================================================================
def run_temp_qa_checks(df: pd.DataFrame, min_bound: float, max_bound: float) -> pd.DataFrame:
    if df.empty:
        return df

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Raw_Date"], format="%d/%m/%y", errors="coerce")

    def qa_check(row):
        issues = []
        if pd.isna(row["Date"]):
            issues.append("Invalid date format")
        tmin = row["MIN TEMP (°C)"]
        tmax = row["MAX TEMP(°C)"]
        if pd.isna(tmin) or pd.isna(tmax):
            issues.append("Missing temp value")
        else:
            if tmin >= tmax:
                issues.append(f"Min ({tmin}) >= Max ({tmax})")
            if not (min_bound <= tmin <= max_bound):
                issues.append(f"Min out of range ({tmin})")
            if not (min_bound <= tmax <= max_bound):
                issues.append(f"Max out of range ({tmax})")
        if row.get("Needs_Review") and row.get("Note"):
            issues.append(str(row["Note"]))
        return "; ".join(issues)

    df["QA_Flag"] = df.apply(qa_check, axis=1)
    df = (
        df.sort_values("Date")
        .drop_duplicates(subset=["Date"], keep="first")
        .reset_index(drop=True)
    )
    return df


def calc_mkt(series: pd.Series) -> Optional[float]:
    vals = series.dropna().tolist()
    if not vals:
        return None
    exps = [math.exp(-83.14472 / (0.008314472 * (t + 273.15))) for t in vals]
    return (10000.0 / (-math.log(sum(exps) / len(exps)))) - 273.15


def build_monthly_summary(df: pd.DataFrame) -> pd.DataFrame:
    valid = df.dropna(subset=["Date", "MIN TEMP (°C)", "MAX TEMP(°C)"]).copy()
    if valid.empty:
        return pd.DataFrame()
    valid["YearMonth"] = valid["Date"].dt.to_period("M").astype(str)
    rows = []
    for ym, grp in valid.groupby("YearMonth"):
        rows.append(
            {
                "Month": ym,
                "Days Recorded": int(grp["MIN TEMP (°C)"].count()),
                "Lowest Min (°C)": round(float(grp["MIN TEMP (°C)"].min()), 1),
                "Highest Max (°C)": round(float(grp["MAX TEMP(°C)"].max()), 1),
                "Avg Min (°C)": round(float(grp["MIN TEMP (°C)"].mean()), 1),
                "Avg Max (°C)": round(float(grp["MAX TEMP(°C)"].mean()), 1),
                "MKT Min (°C)": round(calc_mkt(grp["MIN TEMP (°C)"]), 1),
                "MKT Max (°C)": round(calc_mkt(grp["MAX TEMP(°C)"]), 1),
            }
        )
    return pd.DataFrame(rows)


def generate_temp_excel_bytes(
    df: pd.DataFrame,
    template_bytes: Optional[bytes] = None,
    sheet_name: Optional[str] = None,
    overwrite_existing: bool = False,
) -> tuple[bytes, int]:
    lookup = {}
    for _, row in df.dropna(subset=["Date", "MIN TEMP (°C)", "MAX TEMP(°C)"]).iterrows():
        lookup[pd.to_datetime(row["Date"]).strftime("%Y-%m-%d")] = (
            round(float(row["MIN TEMP (°C)"]), 1),
            round(float(row["MAX TEMP(°C)"]), 1),
        )

    output = io.BytesIO()
    filled_count = 0

    if template_bytes:
        wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
        ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active

        for r in range(1, ws.max_row + 1):
            cell_val = ws.cell(r, 1).value
            date_key = None

            if hasattr(cell_val, "strftime"):
                date_key = cell_val.strftime("%Y-%m-%d")
            elif isinstance(cell_val, str) and cell_val.strip():
                parsed_dt = pd.to_datetime(cell_val.strip(), dayfirst=True, errors="coerce")
                if pd.notna(parsed_dt):
                    date_key = parsed_dt.strftime("%Y-%m-%d")

            if date_key and date_key in lookup:
                existing_b = ws.cell(r, 2).value
                existing_c = ws.cell(r, 3).value
                if overwrite_existing or (existing_b is None and existing_c is None):
                    tmin, tmax = lookup[date_key]
                    ws.cell(r, 2).value = tmin
                    ws.cell(r, 3).value = tmax
                    ws.cell(r, 2).number_format = "0.0"
                    ws.cell(r, 3).number_format = "0.0"
                    filled_count += 1

            if isinstance(ws.cell(r, 4).value, str) and "273.15" in ws.cell(r, 4).value:
                ws.cell(r, 4).value = f'=IF(B{r}="","",B{r}+273.15)'
                ws.cell(r, 5).value = f'=IF(D{r}="","",EXP(-83.14472/(0.008314472*D{r})))'
                ws.cell(r, 6).value = f'=IF(C{r}="","",C{r}+273.15)'
                ws.cell(r, 7).value = f'=IF(F{r}="","",EXP(-83.14472/(0.008314472*F{r})))'

        wb.save(output)
        return output.getvalue(), filled_count

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daily Temp Data"

    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["DATE", "MIN TEMP (°C)", "MAX TEMP(°C)", "MIN K", "MIN EXP", "MAX K", "MAX EXP", "QA FLAG"]
    for col_idx, h in enumerate(headers, 1):
        c = ws.cell(1, col_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    valid_df = df.dropna(subset=["Date"]).reset_index(drop=True)
    for idx, row in valid_df.iterrows():
        r = idx + 2
        ws.cell(r, 1, pd.to_datetime(row["Date"]).to_pydatetime()).number_format = "dd-mm-yy"
        ws.cell(r, 2, row["MIN TEMP (°C)"]).number_format = "0.0"
        ws.cell(r, 3, row["MAX TEMP(°C)"]).number_format = "0.0"
        ws.cell(r, 4, f'=IF(B{r}="","",B{r}+273.15)')
        ws.cell(r, 5, f'=IF(D{r}="","",EXP(-83.14472/(0.008314472*D{r})))')
        ws.cell(r, 6, f'=IF(C{r}="","",C{r}+273.15)')
        ws.cell(r, 7, f'=IF(F{r}="","",EXP(-83.14472/(0.008314472*F{r})))')
        ws.cell(r, 8, str(row.get("QA_Flag", "")))
        for col_idx in range(1, 9):
            ws.cell(r, col_idx).border = border
        filled_count += 1

    sws = wb.create_sheet("Monthly MKT Summary")
    summary_df = build_monthly_summary(valid_df)
    if not summary_df.empty:
        for col_idx, h in enumerate(summary_df.columns, 1):
            c = sws.cell(1, col_idx, h)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border

        for r_idx, (_, srow) in enumerate(summary_df.iterrows(), 2):
            for c_idx, col_name in enumerate(summary_df.columns, 1):
                cell = sws.cell(r_idx, c_idx, srow[col_name])
                if c_idx >= 3:
                    cell.number_format = "0.0"
                cell.border = border

    for sheet in [ws, sws]:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            sheet.column_dimensions[col[0].column_letter].width = max(max_len + 3, 14)

    wb.save(output)
    return output.getvalue(), filled_count


# ===========================================================================
# EQUIPMENT LOG HELPERS
# ===========================================================================
def classify_activity(description: str) -> str:
    """Categorize a utilisation description into Process, Cleaning, Maintenance, or Other."""
    text = str(description or "").strip().lower()
    if not text:
        return "Other"
    if any(k in text for k in ["clean", "wash", "rinse", "sanitiz", "meoh", "methanol"]) or re.search(r"\bcip\b", text):
        return "Cleaning"
    if any(k in text for k in ["maint", "calibrat", "breakdown", "repair", "servicing"]) or re.search(r"\bpm\b", text):
        return "Maintenance"
    if any(k in text for k in ["relocat", "shift", "transfer", "qualif", "validat"]):
        return "Other"
    if any(k in text for k in ["process", "mill", "sift", "blend", "dry", "granulat", "batch", "charg", "pack"]):
        return "Process"
    return "Other"


def run_equip_qa_checks(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df

    df = df.copy()
    df["From Date & Time"] = (df["From_Date"].fillna("") + " " + df["From_Time"].fillna("")).str.strip()
    df["To Date & Time"] = (df["To_Date"].fillna("") + " " + df["To_Time"].fillna("")).str.strip()
    df["Activity Type"] = df["Description of Utilisation"].apply(classify_activity)

    def qa_check(row):
        issues = []
        f_dt = pd.to_datetime(row["From Date & Time"], format="%d/%m/%y %H:%M", errors="coerce")
        t_dt = pd.to_datetime(row["To Date & Time"], format="%d/%m/%y %H:%M", errors="coerce")
        if pd.isna(f_dt):
            issues.append("Check From Date/Time")
        if pd.isna(t_dt):
            issues.append("Check To Date/Time")
        if pd.notna(f_dt) and pd.notna(t_dt) and t_dt <= f_dt:
            issues.append("To Date/Time <= From Date/Time")
        if row.get("Needs_Review") and row.get("Note"):
            issues.append(str(row["Note"]))
        return "; ".join(issues)

    df["QA_Flag"] = df.apply(qa_check, axis=1)
    return df


def build_equip_summaries(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Compute Activity Type and Batch No. summary tables for UI preview."""
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    work = df.copy()
    f_dt = pd.to_datetime(work["From Date & Time"], dayfirst=True, errors="coerce")
    t_dt = pd.to_datetime(work["To Date & Time"], dayfirst=True, errors="coerce")
    work["Duration_Hrs"] = ((t_dt - f_dt).dt.total_seconds() / 3600.0).round(2).fillna(0.0)
    if "Activity Type" not in work.columns:
        work["Activity Type"] = work["Description of Utilisation"].apply(classify_activity)
    else:
        work["Activity Type"] = work["Activity Type"].fillna("").replace("", "Other")
    work["Batch_Clean"] = (
        work["Batch No. (BPR/ECR)"].fillna("").astype(str).str.strip().replace("", "Non-Batch (Idle / General / PM)")
    )

    # 1. Activity Type Summary
    total_hrs = work["Duration_Hrs"].sum()
    act_rows = []
    for act in ["Process", "Cleaning", "Maintenance", "Other"]:
        sub = work[work["Activity Type"] == act]
        hrs = round(float(sub["Duration_Hrs"].sum()), 2)
        if act == "Other" and len(sub) == 0:
            continue
        act_rows.append(
            {
                "Activity Type": act,
                "Entries": int(len(sub)),
                "Total Hours": hrs,
                "% of Total": round((hrs / total_hrs * 100.0), 1) if total_hrs > 0 else 0.0,
            }
        )
    act_df = pd.DataFrame(act_rows)

    # 2. Batch No. Summary
    batch_rows = []
    for b_no, grp in work.groupby("Batch_Clean", sort=True):
        proc_hrs = round(float(grp.loc[grp["Activity Type"] == "Process", "Duration_Hrs"].sum()), 2)
        clean_hrs = round(float(grp.loc[grp["Activity Type"] == "Cleaning", "Duration_Hrs"].sum()), 2)
        maint_hrs = round(float(grp.loc[grp["Activity Type"] == "Maintenance", "Duration_Hrs"].sum()), 2)
        other_hrs = round(float(grp.loc[grp["Activity Type"] == "Other", "Duration_Hrs"].sum()), 2)
        batch_rows.append(
            {
                "Batch No. (BPR/ECR)": b_no,
                "Entries": int(len(grp)),
                "Process (Hrs)": proc_hrs,
                "Cleaning (Hrs)": clean_hrs,
                "Maintenance (Hrs)": maint_hrs,
                "Other (Hrs)": other_hrs,
                "Total Hours": round(float(grp["Duration_Hrs"].sum()), 2),
            }
        )
    batch_df = pd.DataFrame(batch_rows)
    return act_df, batch_df


def generate_equip_excel_bytes(df: pd.DataFrame, equip_no: str, location: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    safe_sheet = f"{equip_no} Log"[:31] if equip_no else "Equipment Log"
    ws.title = safe_sheet

    # Styles (muted navy / slate corporate palette)
    title_fill = PatternFill("solid", fgColor="1E3A5F")
    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    sec_fill = PatternFill("solid", fgColor="334E68")
    sec_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="2B547E")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F4F7FA")
    total_fill = PatternFill("solid", fgColor="E2E8F0")
    body_font = Font(name="Calibri", size=10)
    bold_font = Font(name="Calibri", size=10, bold=True)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # -----------------------------------------------------------------------
    # SHEET 1: Detailed Equipment Usage Log
    # -----------------------------------------------------------------------
    ws.merge_cells("A1:G1")
    title_text = f"Equipment details of {equip_no or 'Unknown'} — Location: {location or 'N/A'}"
    title_cell = ws["A1"]
    title_cell.value = title_text
    title_cell.fill = title_fill
    title_cell.font = title_font
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = [
        "S. No.",
        "Batch No. (BPR/ECR)",
        "Description of Utilisation",
        "From Date & Time",
        "To Date & Time",
        "Duration (Hrs)",
        "Activity Type",
    ]
    ws.row_dimensions[2].height = 22
    for col_idx, h in enumerate(headers, 1):
        c = ws.cell(2, col_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    unique_batches = []
    has_non_batch = False
    used_activities = set()

    for idx, (_, row) in enumerate(df.iterrows(), start=3):
        f_dt = pd.to_datetime(row.get("From Date & Time", ""), dayfirst=True, errors="coerce")
        t_dt = pd.to_datetime(row.get("To Date & Time", ""), dayfirst=True, errors="coerce")

        batch_val = str(row.get("Batch No. (BPR/ECR)", "") or "").strip()
        if not batch_val or batch_val == "-":
            batch_cell_val = "-"
            has_non_batch = True
        else:
            batch_cell_val = batch_val
            if batch_val not in unique_batches:
                unique_batches.append(batch_val)

        desc_val = str(row.get("Description of Utilisation", "") or "")
        act_val = str(row.get("Activity Type", "") or "").strip() or classify_activity(desc_val)
        used_activities.add(act_val)

        c1 = ws.cell(idx, 1, row.get("S. No.", idx - 2))
        c2 = ws.cell(idx, 2, batch_cell_val)
        c3 = ws.cell(idx, 3, desc_val)
        c4 = ws.cell(idx, 4, f_dt.to_pydatetime() if pd.notna(f_dt) else str(row.get("From Date & Time", "")))
        c5 = ws.cell(idx, 5, t_dt.to_pydatetime() if pd.notna(t_dt) else str(row.get("To Date & Time", "")))
        c6 = ws.cell(idx, 6, f'=IF(AND(ISNUMBER(D{idx}),ISNUMBER(E{idx})),ROUND((E{idx}-D{idx})*24,2),0)')
        c7 = ws.cell(idx, 7, act_val)

        c1.alignment = Alignment(horizontal="center", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c5.alignment = Alignment(horizontal="center", vertical="center")
        c6.alignment = Alignment(horizontal="right", vertical="center")
        c7.alignment = Alignment(horizontal="center", vertical="center")

        if pd.notna(f_dt):
            c4.number_format = "dd/mm/yyyy hh:mm"
        if pd.notna(t_dt):
            c5.number_format = "dd/mm/yyyy hh:mm"
        c6.number_format = "0.00"

        for c in (c1, c2, c3, c4, c5, c6, c7):
            c.font = body_font
            c.border = border
            if idx % 2 == 0:
                c.fill = zebra_fill

    last_data_row = len(df) + 2
    if len(df) > 0:
        total_row = last_data_row + 1
        for col_idx in range(1, 8):
            cell = ws.cell(total_row, col_idx)
            cell.border = border
            cell.fill = total_fill
        ws.cell(total_row, 3, "Total Logged Utilisation Hours").font = bold_font
        tot = ws.cell(total_row, 6, f"=SUM(F3:F{last_data_row})")
        tot.font = bold_font
        tot.number_format = "0.00"
        tot.alignment = Alignment(horizontal="right", vertical="center")

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:G{max(last_data_row, 2)}"
    for col_idx, width in {1: 9, 2: 20, 3: 46, 4: 20, 5: 20, 6: 16, 7: 16}.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # -----------------------------------------------------------------------
    # SHEET 2: Summary (Dynamic Formula-Driven by Activity Type & Batch No.)
    # -----------------------------------------------------------------------
    sws = wb.create_sheet("Summary")
    q_sheet = f"'{safe_sheet}'"
    b_range = f"{q_sheet}!$B$3:$B${last_data_row}"
    f_range = f"{q_sheet}!$F$3:$F${last_data_row}"
    g_range = f"{q_sheet}!$G$3:$G${last_data_row}"

    # Row 1: Summary Title Banner
    sws.merge_cells("A1:G1")
    stitle = sws["A1"]
    stitle.value = f"Utilisation Summary — Equipment {equip_no or 'Unknown'} (Location: {location or 'N/A'})"
    stitle.fill = title_fill
    stitle.font = title_font
    stitle.alignment = Alignment(horizontal="center", vertical="center")
    sws.row_dimensions[1].height = 28

    # --- Section 1: Summary by Activity Type ---
    sws.merge_cells("A3:D3")
    s1_hdr = sws["A3"]
    s1_hdr.value = "1. Total Hours by Activity Type"
    s1_hdr.fill = sec_fill
    s1_hdr.font = sec_font
    s1_hdr.alignment = Alignment(horizontal="left", vertical="center")
    sws.row_dimensions[3].height = 22

    act_headers = ["Activity Type", "Entries", "Total Hours", "% of Total"]
    for col_idx, h in enumerate(act_headers, 1):
        c = sws.cell(4, col_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    activity_order = ["Process", "Cleaning", "Maintenance"]
    if "Other" in used_activities:
        activity_order.append("Other")

    act_start_row = 5
    act_end_row = act_start_row + len(activity_order) - 1
    act_tot_row = act_end_row + 1

    for offset, act_name in enumerate(activity_order):
        r = act_start_row + offset
        c1 = sws.cell(r, 1, act_name)
        c2 = sws.cell(r, 2, f'=COUNTIF({g_range},A{r})' if len(df) > 0 else 0)
        c3 = sws.cell(r, 3, f'=SUMIF({g_range},A{r},{f_range})' if len(df) > 0 else 0)
        c4 = sws.cell(r, 4, f'=IF($C${act_tot_row}>0,C{r}/$C${act_tot_row},0)')

        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c3.alignment = Alignment(horizontal="right", vertical="center")
        c4.alignment = Alignment(horizontal="right", vertical="center")

        c2.number_format = "#,##0"
        c3.number_format = "0.00"
        c4.number_format = "0.0%"

        for c in (c1, c2, c3, c4):
            c.font = body_font
            c.border = border
            if r % 2 == 0:
                c.fill = zebra_fill

    # Activity Total Row
    sws.cell(act_tot_row, 1, "Total").font = bold_font
    sws.cell(act_tot_row, 2, f"=SUM(B{act_start_row}:B{act_end_row})").number_format = "#,##0"
    sws.cell(act_tot_row, 3, f"=SUM(C{act_start_row}:C{act_end_row})").number_format = "0.00"
    sws.cell(act_tot_row, 4, f"=SUM(D{act_start_row}:D{act_end_row})").number_format = "0.0%"
    for col_idx in range(1, 5):
        c = sws.cell(act_tot_row, col_idx)
        c.font = bold_font
        c.fill = total_fill
        c.border = border
        c.alignment = Alignment(
            horizontal="left" if col_idx == 1 else ("center" if col_idx == 2 else "right"),
            vertical="center",
        )

    # Embedded Bar Chart for Activity Type Hours
    if len(df) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Total Hours by Activity Type"
        chart.y_axis.title = "Hours"
        chart.x_axis.title = "Activity"
        chart.legend = None
        data_ref = Reference(sws, min_col=3, min_row=4, max_row=act_end_row)
        cats_ref = Reference(sws, min_col=1, min_row=act_start_row, max_row=act_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 13
        chart.height = 7.5
        sws.add_chart(chart, "F3")

    # --- Section 2: Summary by Batch No. (BPR/ECR) ---
    b_sec_row = max(act_tot_row + 3, 12)
    sws.merge_cells(f"A{b_sec_row}:G{b_sec_row}")
    s2_hdr = sws[f"A{b_sec_row}"]
    s2_hdr.value = "2. Total Hours by Batch No. (BPR/ECR)"
    s2_hdr.fill = sec_fill
    s2_hdr.font = sec_font
    s2_hdr.alignment = Alignment(horizontal="left", vertical="center")
    sws.row_dimensions[b_sec_row].height = 22

    b_hdr_row = b_sec_row + 1
    batch_headers = [
        "Batch No. (BPR/ECR)",
        "Entries",
        "Process (Hrs)",
        "Cleaning (Hrs)",
        "Maintenance (Hrs)",
        "Other (Hrs)",
        "Total Hours",
    ]
    for col_idx, h in enumerate(batch_headers, 1):
        c = sws.cell(b_hdr_row, col_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    batch_keys = list(unique_batches)
    if has_non_batch:
        batch_keys.append("-")

    b_start_row = b_hdr_row + 1
    for offset, b_key in enumerate(batch_keys):
        r = b_start_row + offset
        c1 = sws.cell(r, 1, b_key)
        c2 = sws.cell(r, 2, f'=COUNTIF({b_range},A{r})' if len(df) > 0 else 0)
        c3 = sws.cell(r, 3, f'=SUMIFS({f_range},{b_range},A{r},{g_range},"Process")' if len(df) > 0 else 0)
        c4 = sws.cell(r, 4, f'=SUMIFS({f_range},{b_range},A{r},{g_range},"Cleaning")' if len(df) > 0 else 0)
        c5 = sws.cell(r, 5, f'=SUMIFS({f_range},{b_range},A{r},{g_range},"Maintenance")' if len(df) > 0 else 0)
        c6 = sws.cell(r, 6, f'=SUMIFS({f_range},{b_range},A{r},{g_range},"Other")' if len(df) > 0 else 0)
        c7 = sws.cell(r, 7, f"=SUM(C{r}:F{r})")

        c1.alignment = Alignment(horizontal="center", vertical="center")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.number_format = "#,##0"
        for col_c in (c3, c4, c5, c6, c7):
            col_c.alignment = Alignment(horizontal="right", vertical="center")
            col_c.number_format = "0.00"

        for c in (c1, c2, c3, c4, c5, c6, c7):
            c.font = body_font
            c.border = border
            if r % 2 == 0:
                c.fill = zebra_fill
        c7.font = bold_font

    if batch_keys:
        b_end_row = b_start_row + len(batch_keys) - 1
        b_tot_row = b_end_row + 1
        sws.cell(b_tot_row, 1, "Grand Total")
        sws.cell(b_tot_row, 2, f"=SUM(B{b_start_row}:B{b_end_row})").number_format = "#,##0"
        for col_idx in range(3, 8):
            col_ltr = get_column_letter(col_idx)
            cell = sws.cell(b_tot_row, col_idx, f"=SUM({col_ltr}{b_start_row}:{col_ltr}{b_end_row})")
            cell.number_format = "0.00"
        for col_idx in range(1, 8):
            c = sws.cell(b_tot_row, col_idx)
            c.font = bold_font
            c.fill = total_fill
            c.border = border
            c.alignment = Alignment(
                horizontal="center" if col_idx <= 2 else "right",
                vertical="center",
            )

        note_row = b_tot_row + 2
        sws.cell(
            note_row,
            1,
            'Note: Batch No. "-" represents non-batch entries (Idle cleaning, Equipment General cleaning, Preventive Maintenance, and Relocation).',
        ).font = Font(name="Calibri", size=9, italic=True, color="475569")

    for col_idx, width in {1: 24, 2: 12, 3: 16, 4: 16, 5: 18, 6: 14, 7: 16}.items():
        sws.column_dimensions[get_column_letter(col_idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


# ===========================================================================
# SIDEBAR CONFIGURATION
# ===========================================================================
with st.sidebar:
    st.header("📋 Select Log Type")
    app_mode = st.radio(
        "Document Mode",
        options=["Equipment Usage Log (QA031/F01)", "Temperature Log (MKT Excel)"],
        index=0,
    )

    st.divider()
    st.header("⚙️ Settings")

    default_key = os.environ.get("GEMINI_API_KEY", "")
    if not default_key:
        try:
            default_key = st.secrets.get("GEMINI_API_KEY", "")
        except Exception:
            default_key = ""

    api_key = st.text_input(
        "Gemini API Key",
        value=default_key,
        type="password",
        help="Configure GEMINI_API_KEY in .streamlit/secrets.toml so personnel don't have to enter it.",
    )

    model_name = st.text_input(
        "Vision Model",
        value="gemini-3.5-flash-lite",
        help="Defaults to gemini-3.5-flash-lite.",
    ).strip()

    dpi = st.slider("PDF Render DPI", min_value=150, max_value=300, value=200, step=25)
    delay_sec = st.slider(
        "Delay between pages (sec)",
        min_value=0.5,
        max_value=10.0,
        value=4.5,
        step=0.5,
        help="Defaults to 4.5s to stay safely under the Free Tier 15 RPM limit.",
    )

    if app_mode == "Temperature Log (MKT Excel)":
        st.divider()
        st.subheader("QA Alert Bounds (°C)")
        col_b1, col_b2 = st.columns(2)
        min_bound = col_b1.number_input("Min Alert", value=15.0, step=1.0)
        max_bound = col_b2.number_input("Max Alert", value=45.0, step=1.0)


# ===========================================================================
# MODE 1: EQUIPMENT USAGE LOG (QA031/F01)
# ===========================================================================
if app_mode == "Equipment Usage Log (QA031/F01)":
    st.title("⚙️ Handwritten Equipment Usage Log → Excel")
    st.caption(
        "Upload a scanned Equipment Log PDF (e.g., QA031/F01). Automatically extracts Equipment Number, Location, Batch No. (BPR/ECR), Description of Utilisation, From/To Date & Time, and builds a formula-driven Summary sheet."
    )

    equip_pdf = st.file_uploader("Upload Scanned Equipment Log (PDF)", type=["pdf"], key="equip_pdf_uploader")

    for key in ["equip_df", "equip_imgs", "equip_failed", "equip_no", "equip_loc", "equip_pdf_name"]:
        if key not in st.session_state:
            st.session_state[key] = None

    if st.button("🚀 Extract Equipment Log", type="primary", disabled=not equip_pdf):
        if not api_key:
            st.error("Please enter a Gemini API Key in the sidebar (or configure secrets.toml).")
        else:
            client = genai.Client(api_key=api_key)
            doc = fitz.open(stream=equip_pdf.read(), filetype="pdf")
            total_pages = len(doc)

            progress = st.progress(0, text=f"Starting extraction for {total_pages} pages...")
            all_rows = []
            page_images = {}
            failed_pages = []
            detected_equip = ""
            detected_loc = ""

            for page_idx in range(total_pages):
                page_num = page_idx + 1
                progress.progress(page_idx / total_pages, text=f"Reading page {page_num} of {total_pages}...")
                img_bytes = doc[page_idx].get_pixmap(dpi=dpi).tobytes("png")
                page_images[page_num] = img_bytes

                try:
                    parsed = extract_with_retry(
                        client, model_name, img_bytes, EQUIP_EXTRACTION_PROMPT, EquipmentPageExtraction
                    )
                    if not detected_equip and parsed.equipment_number:
                        detected_equip = parsed.equipment_number.strip()
                    if not detected_loc and parsed.location:
                        detected_loc = parsed.location.strip()

                    for rec in parsed.records:
                        all_rows.append(
                            {
                                "Page": page_num,
                                "S. No.": rec.s_no,
                                "Batch No. (BPR/ECR)": rec.batch_no,
                                "Description of Utilisation": rec.description,
                                "From_Date": rec.from_date,
                                "From_Time": rec.from_time,
                                "To_Date": rec.to_date,
                                "To_Time": rec.to_time,
                                "Needs_Review": rec.needs_review,
                                "Note": rec.note,
                            }
                        )
                except Exception as e:
                    failed_pages.append((page_num, str(e)))

                if page_num < total_pages:
                    time.sleep(delay_sec)

            doc.close()
            progress.progress(1.0, text="Extraction complete!")

            st.session_state["equip_df"] = run_equip_qa_checks(pd.DataFrame(all_rows))
            st.session_state["equip_imgs"] = page_images
            st.session_state["equip_failed"] = failed_pages
            st.session_state["equip_no"] = detected_equip
            st.session_state["equip_loc"] = detected_loc
            st.session_state["equip_pdf_name"] = equip_pdf.name

    if st.session_state["equip_df"] is not None:
        df = st.session_state["equip_df"]
        failed = st.session_state["equip_failed"] or []

        st.divider()
        col_h1, col_h2 = st.columns(2)
        equip_no = col_h1.text_input("Equipment Number (for Excel Title)", value=st.session_state["equip_no"] or "")
        equip_loc = col_h2.text_input("Location (for Excel Title)", value=st.session_state["equip_loc"] or "")
        st.session_state["equip_no"] = equip_no
        st.session_state["equip_loc"] = equip_loc

        st.info(f"**Excel Title Preview:** Equipment details of {equip_no or 'Unknown'} — Location: {equip_loc or 'N/A'}")

        m1, m2, m3 = st.columns(3)
        flagged_cnt = int((df["QA_Flag"] != "").sum()) if not df.empty else 0
        m1.metric("Total Entries Extracted", len(df))
        m2.metric("Rows Flagged for Review", flagged_cnt)
        m3.metric("Pages Failed", len(failed))

        if failed:
            with st.expander("⚠️ View Failed Pages", expanded=True):
                for p_num, err in failed:
                    st.error(f"Page {p_num}: {err}")

        if not df.empty:
            tab_rev, tab_sum, tab_exp = st.tabs(
                ["🔍 Review & Edit Entries", "📊 Utilisation Summary", "📥 Download Excel"]
            )
            with tab_rev:
                show_flagged = st.checkbox("Show only flagged rows", value=False, key="equip_flagged")
                col_t, col_i = st.columns([3, 2])
                with col_t:
                    cols = [
                        "Page",
                        "S. No.",
                        "Batch No. (BPR/ECR)",
                        "Description of Utilisation",
                        "Activity Type",
                        "From Date & Time",
                        "To Date & Time",
                        "QA_Flag",
                    ]
                    view_df = df[df["QA_Flag"] != ""][cols] if show_flagged else df[cols]
                    edited = st.data_editor(
                        view_df,
                        use_container_width=True,
                        num_rows="dynamic",
                        column_config={
                            "Activity Type": st.column_config.SelectboxColumn(
                                "Activity Type",
                                options=["Process", "Cleaning", "Maintenance", "Other"],
                                required=True,
                            )
                        },
                        key="equip_editor",
                    )
                    if st.button("💾 Save Edits", key="save_equip_edits"):
                        if show_flagged:
                            df.update(edited)
                            st.session_state["equip_df"] = df
                        else:
                            st.session_state["equip_df"] = edited
                        st.success("Edits saved for Excel export!")

                with col_i:
                    imgs = st.session_state["equip_imgs"]
                    sel_p = st.selectbox("Inspect PDF Page", options=sorted(imgs.keys()), key="equip_page_sel")
                    st.image(imgs[sel_p], caption=f"Page {sel_p}", use_container_width=True)

            with tab_sum:
                act_sum_df, batch_sum_df = build_equip_summaries(st.session_state["equip_df"])
                st.subheader("1. Total Hours by Activity Type")
                st.dataframe(act_sum_df, use_container_width=True, hide_index=True)
                st.subheader("2. Total Hours by Batch No. (BPR/ECR)")
                st.dataframe(batch_sum_df, use_container_width=True, hide_index=True)

            with tab_exp:
                excel_bytes = generate_equip_excel_bytes(st.session_state["equip_df"], equip_no, equip_loc)
                safe_fname = (
                    f"Equipment_Details_{equip_no or 'Log'}_{equip_loc or ''}".strip("_").replace(" ", "_") + ".xlsx"
                )
                st.info(
                    "Workbook includes **2 tabs**: the full chronological log (`"
                    + (f"{equip_no} Log"[:31] if equip_no else "Equipment Log")
                    + "`) and a formula-driven **`Summary`** sheet with total hours by Activity Type and Batch No."
                )
                st.download_button(
                    label="⬇️ Download Equipment Details Excel (.xlsx)",
                    data=excel_bytes,
                    file_name=safe_fname,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )


# ===========================================================================
# MODE 2: TEMPERATURE LOG (MKT EXCEL)
# ===========================================================================
else:
    st.title("🌡️ Handwritten Temperature Log → MKT Excel")
    st.caption(
        "Upload scanned daily temperature monitoring logs (e.g., QA060/F01), verify flagged entries visually, and export directly into your MKT Excel workbook."
    )

    col_u1, col_u2 = st.columns(2)
    with col_u1:
        pdf_file = st.file_uploader("1. Upload Scanned Temperature Log (PDF)", type=["pdf"])
    with col_u2:
        template_file = st.file_uploader("2. (Optional) Upload Existing MKT Excel Template (.xlsx)", type=["xlsx"])

    for key in ["extracted_df", "page_images", "failed_pages", "pdf_name"]:
        if key not in st.session_state:
            st.session_state[key] = None

    if st.button("🚀 Extract Handwritten Data", type="primary", disabled=not pdf_file):
        if not api_key:
            st.error("Please enter a Gemini API Key in the sidebar (or configure secrets.toml).")
        else:
            client = genai.Client(api_key=api_key)
            doc = fitz.open(stream=pdf_file.read(), filetype="pdf")
            total_pages = len(doc)

            progress_bar = st.progress(0, text=f"Starting extraction for {total_pages} pages...")
            all_rows = []
            page_images = {}
            failed_pages = []

            for page_idx in range(total_pages):
                page_num = page_idx + 1
                progress_bar.progress(page_idx / total_pages, text=f"Reading page {page_num} of {total_pages}...")
                img_bytes = doc[page_idx].get_pixmap(dpi=dpi).tobytes("png")
                page_images[page_num] = img_bytes

                try:
                    parsed = extract_with_retry(
                        client, model_name, img_bytes, TEMP_EXTRACTION_PROMPT, PageExtraction
                    )
                    for rec in parsed.page_records:
                        all_rows.append(
                            {
                                "Page": page_num,
                                "Raw_Date": rec.date,
                                "MIN TEMP (°C)": rec.min_temp_c,
                                "MAX TEMP(°C)": rec.max_temp_c,
                                "Needs_Review": rec.needs_review,
                                "Note": rec.note,
                            }
                        )
                except Exception as e:
                    failed_pages.append((page_num, str(e)))

                if page_num < total_pages:
                    time.sleep(delay_sec)

            doc.close()
            progress_bar.progress(1.0, text="Extraction complete!")

            st.session_state["extracted_df"] = run_temp_qa_checks(pd.DataFrame(all_rows), min_bound, max_bound)
            st.session_state["page_images"] = page_images
            st.session_state["failed_pages"] = failed_pages
            st.session_state["pdf_name"] = pdf_file.name

    if st.session_state["extracted_df"] is not None:
        df = st.session_state["extracted_df"]
        failed_pages = st.session_state["failed_pages"] or []

        st.divider()
        m1, m2, m3 = st.columns(3)
        flagged_count = int((df["QA_Flag"] != "").sum()) if not df.empty else 0
        m1.metric("Unique Dates Extracted", int(df["Date"].notna().sum()) if not df.empty else 0)
        m2.metric("Rows Flagged for QA Review", flagged_count)
        m3.metric("Pages Failed", len(failed_pages))

        if failed_pages:
            with st.expander("⚠️ View Failed Pages (API Errors)", expanded=True):
                for p_num, err in failed_pages:
                    st.error(f"Page {p_num}: {err}")

        if not df.empty:
            tab_review, tab_summary, tab_export = st.tabs(
                ["🔍 Review & Edit Data", "📊 Monthly MKT Preview", "📥 Export to Excel"]
            )

            with tab_review:
                show_only_flagged = st.checkbox("Show only flagged rows", value=False)
                col_table, col_img = st.columns([3, 2])
                with col_table:
                    display_cols = ["Page", "Date", "MIN TEMP (°C)", "MAX TEMP(°C)", "QA_Flag"]
                    view_df = df[df["QA_Flag"] != ""][display_cols] if show_only_flagged else df[display_cols]
                    edited_df = st.data_editor(
                        view_df,
                        use_container_width=True,
                        num_rows="dynamic",
                        column_config={
                            "Page": st.column_config.NumberColumn("Page", disabled=True, width="small"),
                            "Date": st.column_config.DateColumn("Date", format="DD/MM/YYYY"),
                            "MIN TEMP (°C)": st.column_config.NumberColumn("MIN TEMP (°C)", format="%.1f"),
                            "MAX TEMP(°C)": st.column_config.NumberColumn("MAX TEMP(°C)", format="%.1f"),
                            "QA_Flag": st.column_config.TextColumn("QA Flag / Verification Note"),
                        },
                        key="data_editor",
                    )
                    if st.button("💾 Save Edits"):
                        if show_only_flagged:
                            df.update(edited_df)
                            st.session_state["extracted_df"] = df
                        else:
                            st.session_state["extracted_df"] = edited_df
                        st.success("Edits saved for Excel export!")

                with col_img:
                    page_imgs = st.session_state["page_images"]
                    selected_page = st.selectbox("Select PDF Page to Inspect", options=sorted(page_imgs.keys()))
                    st.image(page_imgs[selected_page], caption=f"Page {selected_page}", use_container_width=True)

            with tab_summary:
                summary_df = build_monthly_summary(st.session_state["extracted_df"])
                if not summary_df.empty:
                    st.dataframe(summary_df, use_container_width=True, hide_index=True)

            with tab_export:
                export_df = st.session_state["extracted_df"]
                if template_file:
                    template_bytes = template_file.getvalue()
                    wb_preview = openpyxl.load_workbook(io.BytesIO(template_bytes), read_only=True)
                    sheet_names = wb_preview.sheetnames
                    wb_preview.close()

                    selected_sheet = st.selectbox("Select Target Worksheet in Template", options=sheet_names)
                    overwrite = st.checkbox("Overwrite existing temperature cells in template", value=False)
                    excel_bytes, filled = generate_temp_excel_bytes(
                        export_df,
                        template_bytes=template_bytes,
                        sheet_name=selected_sheet,
                        overwrite_existing=overwrite,
                    )
                    st.info(f"Ready to export: **{filled} daily rows** populated in `{selected_sheet}`.")
                    st.download_button(
                        label="⬇️ Download Updated MKT Template (.xlsx)",
                        data=excel_bytes,
                        file_name=f"Updated_{template_file.name}",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )
                else:
                    excel_bytes, filled = generate_temp_excel_bytes(export_df)
                    st.info(f"Generated standalone MKT workbook with **{filled} daily rows**.")
                    st.download_button(
                        label="⬇️ Download Standalone MKT Workbook (.xlsx)",
                        data=excel_bytes,
                        file_name="Extracted_Temperature_MKT.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )
