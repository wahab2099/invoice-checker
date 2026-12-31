"""
Invoice Checker & Excel Helper  |  مدقق الفواتير
Run with:  python -m streamlit run app.py
"""

import io
import re
from typing import Optional

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from pydantic import BaseModel

# Free-tier models. If Google renames them, edit this list.
MODELS = ["gemini-3.8-flash", "gemini-3.5-flash-lite"]

# Rounding difference we ignore (0.05 of the currency)
TOLERANCE = 0.05


# ---------- 1. The shape of the data we want back from Gemini ----------
class LineItem(BaseModel):
    item_name: Optional[str] = None
    quantity: Optional[float] = None
    unit_price: Optional[float] = None
    line_total: Optional[float] = None


class Invoice(BaseModel):
    supplier_name: Optional[str] = None
    invoice_number: Optional[str] = None
    invoice_date: Optional[str] = None
    currency: Optional[str] = None
    line_items: list[LineItem] = []
    subtotal: Optional[float] = None
    tax: Optional[float] = None
    discount: Optional[float] = None
    final_total: Optional[float] = None


PROMPT = """You are reading ONE invoice (Arabic, English, or both).
Extract the data exactly as written.
- Keep names in their original language.
- Do NOT calculate or correct any number. If the invoice has a math mistake, copy it as is.
- Convert Arabic digits (٠-٩) to normal digits and remove thousands separators.
- If something is missing or unreadable, return null. Never guess.
- Write invoice_date as YYYY-MM-DD when it is clear.
"""


# ---------- 2. Ask Gemini to read a file ----------
def read_invoice(client, model, file_bytes, mime_type):
    response = client.models.generate_content(
        model=model,
        contents=[types.Part.from_bytes(data=file_bytes, mime_type=mime_type), PROMPT],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=Invoice,
        ),
    )
    return Invoice.model_validate_json(response.text)


# ---------- 3. Error checks ----------
def differs(a, b):
    return abs(a - b) > TOLERANCE


def check_math(inv):
    """Return a list of problems (empty list = all good)."""
    problems = []

    if not inv.line_items:
        problems.append("No items found / لم يتم العثور على أصناف")

    for i, item in enumerate(inv.line_items, start=1):
        if None in (item.quantity, item.unit_price, item.line_total):
            problems.append(f"Line {i}: missing number / رقم ناقص")
        elif differs(item.quantity * item.unit_price, item.line_total):
            problems.append(
                f"Line {i}: {item.quantity:g} × {item.unit_price:g} ≠ "
                f"{item.line_total:g} / خطأ في الضرب"
            )

    if inv.final_total is None:
        problems.append("Final total missing / المجموع النهائي مفقود")

    totals = [item.line_total for item in inv.line_items]
    if totals and None not in totals:
        items_sum = sum(totals)
        if inv.subtotal is not None and differs(items_sum, inv.subtotal):
            problems.append(f"Items add to {items_sum:g}, subtotal says {inv.subtotal:g} / المجموع الفرعي خطأ")

        # Expected final = items + tax - discount
        expected = items_sum + (inv.tax or 0) - abs(inv.discount or 0)
        if inv.final_total is not None and differs(expected, inv.final_total):
            problems.append(f"Expected {expected:g}, total says {inv.final_total:g} / المجموع النهائي خطأ")

    return problems


def clean_number(invoice_number):
    """Make 'INV - 001' and 'inv-001' count as the same number."""
    if not invoice_number:
        return ""
    return re.sub(r"\s+", "", invoice_number).upper()


def build_tables(records):
    """Turn saved records into two tables: Summary and Item Details."""
    numbers = [clean_number(r["invoice"].invoice_number) for r in records]
    summary, items = [], []

    for record, number in zip(records, numbers):
        inv = record["invoice"]
        math_problems = check_math(inv)

        if not number:
            duplicate = "No invoice number / لا يوجد رقم فاتورة"
        elif numbers.count(number) > 1:
            suppliers = {
                (r["invoice"].supplier_name or "").strip()
                for r, n in zip(records, numbers) if n == number
            }
            duplicate = "Duplicate number / رقم مكرر"
            if len(suppliers) > 1:
                duplicate += " (different suppliers / موردون مختلفون)"
        else:
            duplicate = ""

        has_problem = bool(math_problems or duplicate)
        summary.append({
            "File": record["file"],
            "Supplier / المورد": inv.supplier_name,
            "Invoice No / رقم": inv.invoice_number,
            "Date / التاريخ": inv.invoice_date,
            "Currency / العملة": inv.currency,
            "Subtotal": inv.subtotal,
            "Tax": inv.tax,
            "Discount": inv.discount,
            "Final Total / المجموع": inv.final_total,
            "Status / Notes": "⚠️ CHECK / راجع" if has_problem else "✅ OK / سليم",
            "Math Warnings": " | ".join(math_problems),
            "Duplicate Warnings": duplicate,
        })

        for item in inv.line_items:
            ok = (
                None not in (item.quantity, item.unit_price, item.line_total)
                and not differs(item.quantity * item.unit_price, item.line_total)
            )
            items.append({
                "File": record["file"],
                "Invoice No / رقم": inv.invoice_number,
                "Supplier / المورد": inv.supplier_name,
                "Item / الصنف": item.item_name,
                "Quantity / الكمية": item.quantity,
                "Unit Price / السعر": item.unit_price,
                "Line Total / الإجمالي": item.line_total,
                "Currency / العملة": inv.currency,
                "Status / Notes": "✅ OK" if ok else "⚠️ Math error / خطأ حسابي",
            })

    item_columns = [
        "File", "Invoice No / رقم", "Supplier / المورد", "Item / الصنف", "Quantity / الكمية",
        "Unit Price / السعر", "Line Total / الإجمالي", "Currency / العملة", "Status / Notes",
    ]
    return pd.DataFrame(summary), pd.DataFrame(items, columns=item_columns)


# ---------- 4. Excel export ----------
def make_excel(summary_df, items_df):
    buffer = io.BytesIO()
    header_fill = PatternFill("solid", fgColor="1F4E78")
    warning_fill = PatternFill("solid", fgColor="FFC7CE")  # light red

    def safe(value):
        # Remove hidden characters that Excel rejects
        return ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, df in (("Summary", summary_df), ("Item Details", items_df)):
            df = df.apply(lambda column: column.map(safe))
            df.to_excel(writer, sheet_name=name, index=False)
            sheet = writer.sheets[name]
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            for cell in sheet[1]:
                cell.font = Font(name="Arial", bold=True, color="FFFFFF")
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", wrap_text=True)

            status_col = list(df.columns).index("Status / Notes")
            for row in sheet.iter_rows(min_row=2):
                warning = str(row[status_col].value).startswith("⚠")
                for cell in row:
                    # Text from an invoice must never run as an Excel formula
                    if cell.data_type == "f":
                        cell.data_type = "s"
                    cell.font = Font(name="Arial")
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.00"
                    if warning:
                        cell.fill = warning_fill

            for column in sheet.columns:
                longest = max(len(str(c.value or "")) for c in column)
                sheet.column_dimensions[column[0].column_letter].width = min(max(longest + 3, 12), 50)

    return buffer.getvalue()


# ---------- 5. The web page ----------
st.set_page_config(page_title="Invoice Checker", page_icon="🧾", layout="wide")
st.title("🧾 Invoice Checker | مدقق الفواتير")

if "records" not in st.session_state:
    st.session_state.records = []

with st.sidebar:
    api_key = st.text_input("Gemini API Key", type="password").strip()
    model = st.selectbox("Model", MODELS)
    st.caption("Your files are sent to Google to be read.")
    if st.button("🗑️ Clear all results"):
        st.session_state.records = []

files = st.file_uploader(
    "Upload invoices / ارفع الفواتير",
    type=["jpg", "jpeg", "png", "pdf"],
    accept_multiple_files=True,
)
st.caption("One invoice per file.")

if st.button("🔍 Check invoices / افحص", type="primary"):
    if not api_key:
        st.error("Paste your Gemini API key in the sidebar first.")
    elif not files:
        st.error("Upload at least one file first.")
    else:
        client = genai.Client(api_key=api_key)
        # Files already read in earlier clicks (not read again)
        already_read = {r["file_id"] for r in st.session_state.records}
        progress = st.progress(0.0)

        for index, file in enumerate(files, start=1):
            if file.file_id in already_read:
                progress.progress(index / len(files))
                continue
            try:
                with st.spinner(f"Reading {file.name}..."):
                    invoice = read_invoice(client, model, file.getvalue(), file.type)
                st.session_state.records.append(
                    {"file": file.name, "file_id": file.file_id, "invoice": invoice}
                )
            except Exception as error:
                st.error(f"Could not read {file.name}: {error}")
            progress.progress(index / len(files))

if st.session_state.records:
    summary_df, items_df = build_tables(st.session_state.records)

    def highlight(row):
        color = "background-color: #ffb3a7; color: black" if row["Status / Notes"].startswith("⚠") else ""
        return [color] * len(row)

    st.subheader("Summary / الملخص")
    st.dataframe(summary_df.style.apply(highlight, axis=1), hide_index=True)

    # Full warning text, easier to read than inside the table
    for _, row in summary_df.iterrows():
        notes = " | ".join(n for n in (row["Math Warnings"], row["Duplicate Warnings"]) if n)
        if notes:
            st.warning(f"{row['File']}: {notes}")

    st.subheader("Items / الأصناف")
    if not items_df.empty:
        st.dataframe(items_df.style.apply(highlight, axis=1), hide_index=True)

    st.download_button(
        "⬇️ Download Excel Report (.xlsx)",
        data=make_excel(summary_df, items_df),
        file_name="invoice_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
