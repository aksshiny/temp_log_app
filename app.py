import io
import math
import os
import time
from typing import List, Optional

import fitz  # PyMuPDF
import openpyxl
import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pydantic import BaseModel, Field

# ---------------------------------------------------------------------------
# Page Configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Temperature Log PDF to MKT Excel",
    page_icon="🌡️",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Structured Extraction Schema & Prompt
# ---------------------------------------------------------------------------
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


EXTRACTION_PROMPT = """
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

# ---------------------------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------------------------
def run_qa_checks(df: pd.DataFrame, min_bound: float, max_bound: float) -> pd.DataFrame:
    """Parse dates, deduplicate, and flag out-of-range or ambiguous records."""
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
    """Calculate Mean Kinetic Temperature (MKT) in °C using USP/ICH Delta H = 83.14472 kJ/mol."""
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


def extract_page_with_retry(
    client: genai.Client,
    model_name: str,
    img_bytes: bytes,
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
                    EXTRACTION_PROMPT,
                ],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=PageExtraction,
                    temperature=0.0,
                ),
            )
            return PageExtraction.model_validate_json(response.text)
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


def generate_excel_bytes(
    df: pd.DataFrame,
    template_bytes: Optional[bytes] = None,
    sheet_name: Optional[str] = None,
    overwrite_existing: bool = False,
) -> tuple[bytes, int]:
    """Populate an existing MKT Excel template or build a standalone workbook."""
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

            # Guard Kelvin/EXP formulas so empty days don't evaluate as 0°C (273.15 K)
            if isinstance(ws.cell(r, 4).value, str) and "273.15" in ws.cell(r, 4).value:
                ws.cell(r, 4).value = f'=IF(B{r}="","",B{r}+273.15)'
                ws.cell(r, 5).value = f'=IF(D{r}="","",EXP(-83.14472/(0.008314472*D{r})))'
                ws.cell(r, 6).value = f'=IF(C{r}="","",C{r}+273.15)'
                ws.cell(r, 7).value = f'=IF(F{r}="","",EXP(-83.14472/(0.008314472*F{r})))'

        wb.save(output)
        return output.getvalue(), filled_count

    # Standalone Workbook Mode
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daily Temp Data"

    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [
        "DATE",
        "MIN TEMP (°C)",
        "MAX TEMP(°C)",
        "MIN K",
        "MIN EXP",
        "MAX K",
        "MAX EXP",
        "QA FLAG",
    ]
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

    # Monthly MKT Summary Sheet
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


# ---------------------------------------------------------------------------
# Sidebar Configuration
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Settings")

    # Automatically loads from .streamlit/secrets.toml or environment variable if configured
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
        help="Defaults to gemini-3.5-flash-lite. You can update the model name here anytime without editing code.",
    ).strip()

    dpi = st.slider("PDF Render DPI", min_value=150, max_value=300, value=200, step=25)
    delay_sec = st.slider(
        "Delay between pages (sec)",
        min_value=0.5,
        max_value=10.0,
        value=4.5,
        step=0.5,
        help="Defaults to 4.5s to stay safely under the Free Tier 15 RPM limit. Lower to 1.0s on a paid tier.",
    )

    st.divider()
    st.subheader("QA Alert Bounds (°C)")
    col_b1, col_b2 = st.columns(2)
    min_bound = col_b1.number_input("Min Alert", value=15.0, step=1.0)
    max_bound = col_b2.number_input("Max Alert", value=45.0, step=1.0)


# ---------------------------------------------------------------------------
# Main UI
# ---------------------------------------------------------------------------
st.title("🌡️ Handwritten Temperature Log → MKT Excel")
st.caption(
    "Upload scanned daily temperature monitoring logs (e.g., QA060/F01), verify flagged entries visually, and export directly into your MKT Excel workbook."
)

# Step 1: File Uploads
col_u1, col_u2 = st.columns(2)
with col_u1:
    pdf_file = st.file_uploader(
        "1. Upload Scanned Temperature Log (PDF)",
        type=["pdf"],
    )
with col_u2:
    template_file = st.file_uploader(
        "2. (Optional) Upload Existing MKT Excel Template (.xlsx)",
        type=["xlsx"],
    )

# Initialize session state
for key in ["extracted_df", "page_images", "failed_pages", "pdf_name"]:
    if key not in st.session_state:
        st.session_state[key] = None

# Step 2: Run Extraction
if st.button("🚀 Extract Handwritten Data", type="primary", disabled=not pdf_file):
    if not api_key:
        st.error("Please enter a Gemini API Key in the sidebar (or configure it in .streamlit/secrets.toml).")
    elif not model_name:
        st.error("Please specify a Vision Model name in the sidebar (e.g., gemini-3.5-flash-lite).")
    else:
        client = genai.Client(api_key=api_key)
        pdf_bytes = pdf_file.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        total_pages = len(doc)

        progress_bar = st.progress(0, text=f"Starting extraction for {total_pages} pages...")
        all_rows = []
        page_images = {}
        failed_pages = []

        for page_idx in range(total_pages):
            page_num = page_idx + 1
            progress_bar.progress(
                page_idx / total_pages,
                text=f"Reading page {page_num} of {total_pages}...",
            )
            pix = doc[page_idx].get_pixmap(dpi=dpi)
            img_bytes = pix.tobytes("png")
            page_images[page_num] = img_bytes

            try:
                parsed = extract_page_with_retry(client, model_name, img_bytes)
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

        raw_df = pd.DataFrame(all_rows)
        st.session_state["extracted_df"] = run_qa_checks(raw_df, min_bound, max_bound)
        st.session_state["page_images"] = page_images
        st.session_state["failed_pages"] = failed_pages
        st.session_state["pdf_name"] = pdf_file.name

# Step 3: QA Review, Visual Verification & Inline Editing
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

    if df.empty:
        st.warning("No temperature records were extracted. Check the PDF quality or API key.")
    else:
        tab_review, tab_summary, tab_export = st.tabs(
            ["🔍 Review & Edit Data", "📊 Monthly MKT Preview", "📥 Export to Excel"]
        )

        with tab_review:
            show_only_flagged = st.checkbox("Show only flagged rows", value=False)
            col_table, col_img = st.columns([3, 2])

            with col_table:
                st.subheader("Extracted Records (Double-click any cell to edit)")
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
                st.subheader("Scanned Page Viewer")
                page_imgs = st.session_state["page_images"]
                selected_page = st.selectbox(
                    "Select PDF Page to Inspect",
                    options=sorted(page_imgs.keys()),
                )
                st.image(
                    page_imgs[selected_page],
                    caption=f"Page {selected_page} — {st.session_state['pdf_name']}",
                    use_container_width=True,
                )

        with tab_summary:
            st.subheader("Calculated Monthly MKT Summary")
            summary_df = build_monthly_summary(st.session_state["extracted_df"])
            if not summary_df.empty:
                st.dataframe(summary_df, use_container_width=True, hide_index=True)
            else:
                st.info("Not enough valid temperature rows to compute MKT.")

        with tab_export:
            st.subheader("Download MKT Excel Workbook")
            export_df = st.session_state["extracted_df"]

            if template_file:
                template_bytes = template_file.getvalue()
                wb_preview = openpyxl.load_workbook(io.BytesIO(template_bytes), read_only=True)
                sheet_names = wb_preview.sheetnames
                wb_preview.close()

                selected_sheet = st.selectbox("Select Target Worksheet in Template", options=sheet_names)
                overwrite = st.checkbox(
                    "Overwrite existing temperature cells in template",
                    value=False,
                    help="Leave unchecked to only fill blank dates while preserving earlier months.",
                )

                excel_bytes, filled = generate_excel_bytes(
                    export_df,
                    template_bytes=template_bytes,
                    sheet_name=selected_sheet,
                    overwrite_existing=overwrite,
                )
                st.info(f"Ready to export: **{filled} daily rows** matched and populated in `{selected_sheet}`.")
                st.download_button(
                    label="⬇️ Download Updated MKT Template (.xlsx)",
                    data=excel_bytes,
                    file_name=f"Updated_{template_file.name}",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )
            else:
                excel_bytes, filled = generate_excel_bytes(export_df)
                st.info(f"No template uploaded — generated a standalone MKT workbook with **{filled} daily rows**.")
                st.download_button(
                    label="⬇️ Download Standalone MKT Workbook (.xlsx)",
                    data=excel_bytes,
                    file_name="Extracted_Temperature_MKT.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )
