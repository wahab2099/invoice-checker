"""Invoice Checker & Excel Helper | مدقق الفواتير
Run:  streamlit run app.py
"""
import hashlib, html, io, re, time

import pandas as pd
import streamlit as st
from google import genai
from google.genai import errors, types
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageOps
from pydantic import BaseModel

# ---------- Settings ----------
PRIMARY = ("gemini-3.5-flash-lite", "minimal")   # (model, thinking level): fastest
FALLBACK = ("gemini-3.8-flash", "low")           # used if the first stays overloaded
WAITS = [3, 6, 10]                               # seconds between retries
PAUSE = 2                                        # seconds between invoices
TOLERANCE = 0.05
TEMPORARY = {429, 500, 502, 503, 504}

PROMPT = """Extract this invoice (Arabic/English). Copy numbers exactly, never calculate or fix them.
Use digits 0-9 without thousands separators. Keep original names. Date as YYYY-MM-DD if clear.
Return null if missing or unreadable."""


class LineItem(BaseModel):
    item_name: str | None = None
    quantity: float | None = None
    unit_price: float | None = None
    line_total: float | None = None


class Invoice(BaseModel):
    supplier_name: str | None = None
    invoice_number: str | None = None
    invoice_date: str | None = None
    currency: str | None = None
    line_items: list[LineItem] = []
    tax: float | None = None        # tax/discount prevent false "wrong total" alarms
    discount: float | None = None
    final_total: float | None = None


# ---------- Reading invoices ----------
def prepare(data, name):
    """PDFs go as they are. Photos are rotated, shrunk and saved as JPEG."""
    if name.lower().endswith(".pdf"):
        return data, "application/pdf"
    image = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGBA")
    white = Image.new("RGBA", image.size, "white")   # transparent PNGs stay readable
    image = Image.alpha_composite(white, image).convert("RGB")
    image.thumbnail((1400, 1400), Image.LANCZOS)     # longest side max 1400px
    out = io.BytesIO()
    image.save(out, "JPEG", quality=85)
    return out.getvalue(), "image/jpeg"


def ask_gemini(client, model, level, data, mime):
    response = client.models.generate_content(
        model=model,
        contents=[types.Part.from_bytes(data=data, mime_type=mime), PROMPT],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=Invoice,
            thinking_config=types.ThinkingConfig(thinking_level=level),
        ),
    )
    return Invoice.model_validate_json(response.text)


def is_temporary(error):
    if isinstance(error, errors.APIError):
        return error.code in TEMPORARY
    return "timeout" in type(error).__name__.lower() or "connect" in type(error).__name__.lower()


def read_with_retry(client, data, mime, status):
    for wait in WAITS + [None]:          # 1 try + 3 retries
        try:
            return ask_gemini(client, *PRIMARY, data, mime)
        except Exception as error:
            if not is_temporary(error):
                raise
            if wait:
                status.info(f"⏳ Server busy, retrying in {wait}s... / الخادم مشغول")
                time.sleep(wait)
    status.info("🔁 Trying the backup model... / نجرب النموذج الاحتياطي")
    return ask_gemini(client, *FALLBACK, data, mime)


def scan(api_key, jobs):
    """jobs = {file_hash: (file_name, file_bytes)}. Saves each result immediately."""
    client = genai.Client(api_key=api_key, http_options=types.HttpOptions(timeout=60_000))
    bar, status = st.progress(0.0), st.empty()
    for i, (key, (name, data)) in enumerate(jobs.items()):
        if i:
            time.sleep(PAUSE)
        status.info(f"🔎 Scanning invoice {i + 1} of {len(jobs)}: {name}")
        start = time.time()
        try:
            invoice = read_with_retry(client, *prepare(data, name), status)
            result = {"file": name, "invoice": invoice}
        except Exception as error:
            result = {"file": name, "invoice": None, "data": data, "error": str(error)[:300]}
        result["seconds"] = time.time() - start
        st.session_state.results[key] = result
        bar.progress((i + 1) / len(jobs))


# ---------- Checks ----------
def differs(a, b):
    return abs(a - b) > TOLERANCE + 1e-9


def line_ok(x):
    return None not in (x.quantity, x.unit_price, x.line_total) and not differs(x.quantity * x.unit_price, x.line_total)


def number_key(text):
    return re.sub(r"\s+", "", text or "").upper()


def build_tables(results):
    good = [r for r in results if r["invoice"]]
    numbers = [number_key(r["invoice"].invoice_number) for r in good]
    summary, items = [], []
    for r, number in zip(good, numbers):
        inv, errs, warns = r["invoice"], [], []
        for i, x in enumerate(inv.line_items, 1):
            if None in (x.quantity, x.unit_price, x.line_total):
                warns.append(f"Line {i}: missing number / رقم ناقص")
            elif not line_ok(x):
                errs.append(f"Line {i}: {x.quantity:g} × {x.unit_price:g} ≠ {x.line_total:g} / خطأ في الضرب")
        totals = [x.line_total for x in inv.line_items]
        if not totals:
            warns.append("No items found / لا توجد أصناف")
        if inv.final_total is None:
            warns.append("Total missing / المجموع مفقود")
        elif totals and None not in totals:
            expected = sum(totals) + (inv.tax or 0) - abs(inv.discount or 0)
            if differs(expected, inv.final_total):
                errs.append(f"Expected {expected:,.2f}, total says {inv.final_total:,.2f} / المجموع خطأ")
        if not number:
            warns.append("No invoice number / لا يوجد رقم")
        elif numbers.count(number) > 1:
            warns.append("Duplicate invoice number / رقم فاتورة مكرر")
        status = "❌ Error" if errs else "⚠️ Warning" if warns else "✅ OK"
        summary.append({
            "Status": status, "Supplier / المورد": inv.supplier_name,
            "Invoice No / رقم": inv.invoice_number, "Date / التاريخ": inv.invoice_date,
            "Total / المجموع": inv.final_total, "Currency / العملة": inv.currency,
            "Notes / ملاحظات": " | ".join(errs + warns), "File": r["file"],
        })
        for x in inv.line_items:
            items.append({
                "Status": "✅ OK" if line_ok(x) else "⚠️ Check", "Invoice No / رقم": inv.invoice_number,
                "Item / الصنف": x.item_name, "Quantity / الكمية": x.quantity,
                "Unit Price / السعر": x.unit_price, "Line Total / الإجمالي": x.line_total,
                "File": r["file"],
            })
    columns = ["Status", "Invoice No / رقم", "Item / الصنف", "Quantity / الكمية",
               "Unit Price / السعر", "Line Total / الإجمالي", "File"]
    return pd.DataFrame(summary), pd.DataFrame(items, columns=columns)


def make_excel(summary, items):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for title, df in (("Summary", summary), ("Item Details", items)):
            clean = df.apply(lambda c: c.map(lambda v: ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v))
            clean.to_excel(writer, sheet_name=title, index=False)
            sheet = writer.sheets[title]
            sheet.freeze_panes, sheet.auto_filter.ref = "A2", sheet.dimensions
            for row in sheet.iter_rows():
                header = row[0].row == 1
                bad = not str(row[0].value).startswith("✅")
                for cell in row:
                    if cell.data_type == "f":      # invoice text must never run as a formula
                        cell.data_type = "s"
                    arabic = bool(re.search("[\u0600-\u06FF]", str(cell.value or "")))
                    cell.alignment = Alignment(vertical="center", wrap_text=True,
                                               horizontal="right" if arabic and not header else None)
                    cell.font = Font(name="Arial", size=12, bold=header, color="FFFFFF" if header else "000000")
                    if header:
                        cell.fill = PatternFill("solid", fgColor="1F4E78")
                    elif bad:
                        cell.fill = PatternFill("solid", fgColor="FFC7CE")
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.00"
            for col in sheet.columns:
                longest = max(len(str(c.value or "")) for c in col)
                sheet.column_dimensions[col[0].column_letter].width = min(max(longest + 4, 14), 55)
    return buffer.getvalue()


def show_table(df):
    """Big, readable HTML table with colored rows. All invoice text is escaped."""
    def cell(v):
        if pd.isna(v):
            return "—"
        return html.escape(f"{v:,.2f}" if isinstance(v, float) else str(v))

    head = "".join(f"<th>{html.escape(c)}</th>" for c in df.columns)
    body = ""
    for row in df.itertuples(index=False):
        kind = "ok" if row[0].startswith("✅") else "err" if row[0].startswith("❌") else "warn"
        body += f"<tr class='{kind}'>" + "".join(f"<td dir='auto'>{cell(v)}</td>" for v in row) + "</tr>"
    st.markdown(f"<div class='wrap'><table class='inv'><tr>{head}</tr>{body}</table></div>", unsafe_allow_html=True)


# ---------- Page ----------
st.set_page_config(page_title="Invoice Checker", page_icon="🧾", layout="wide")
st.markdown("""<style>
.stButton button, .stDownloadButton button {min-height:64px; border-radius:14px; border:2px solid #2563eb;}
.stButton button p, .stDownloadButton button p {font-size:1.25rem; font-weight:700;}
.stButton button[kind="primary"] {background:#2563eb; color:white;}
.stDownloadButton button {background:#15803d; border-color:#15803d; color:white;}
.wrap {overflow-x:auto; margin-bottom:1rem;}
table.inv {width:100%; border-collapse:collapse; font-size:1.05rem;}
table.inv th, table.inv td {padding:14px 12px; border:1px solid rgba(128,128,128,.35); text-align:start;}
tr.ok td:first-child {background:rgba(22,163,74,.25); font-weight:700;}
tr.warn {background:rgba(245,158,11,.22);} tr.err {background:rgba(220,38,38,.25);}
</style>""", unsafe_allow_html=True)

st.session_state.setdefault("results", {})
st.session_state.setdefault("uploader", 0)

with st.sidebar:
    api_key = st.text_input("Gemini API Key", type="password").strip()
    if not api_key:
        try:
            api_key = st.secrets.get("GEMINI_API_KEY", "")
        except Exception:
            api_key = ""
    st.info("**How to use**\n\n- Upload bills\n- Press Scan\n- Download Excel")

st.title("🧾 Invoice Checker | مدقق الفواتير")

st.header("1️⃣ Upload Bills / ارفع الفواتير")
files = st.file_uploader("JPG, PNG or PDF — one invoice per file", type=["jpg", "jpeg", "png", "pdf"],
                         accept_multiple_files=True, key=f"up{st.session_state.uploader}")
uploads = {}
for f in files or []:
    uploads[hashlib.sha256(f.getvalue()).hexdigest()] = (f.name, f.getvalue())
if files and len(uploads) < len(files):
    st.warning("The same file was uploaded more than once. It is counted once. / ملف مكرر")

st.header("2️⃣ Scan Bills / افحص الفواتير")
results = st.session_state.results
failed = {k: (r["file"], r["data"]) for k, r in results.items() if not r["invoice"]}
c1, c2, c3 = st.columns([2, 1, 1])
scan_clicked = c1.button("🔍 Scan Invoices", type="primary", width="stretch")
retry_clicked = c2.button("🔁 Retry Failed", width="stretch", disabled=not failed)
if c3.button("🗑️ Clear All", width="stretch"):
    st.session_state.results = {}
    st.session_state.uploader += 1       # also empties the uploader
    st.rerun()

if scan_clicked or retry_clicked:
    # Successful scans are never sent again
    jobs = failed if retry_clicked else {
        k: v for k, v in uploads.items() if not results.get(k, {}).get("invoice")}
    if not api_key:
        st.error("Paste your Gemini API key in the sidebar (top-left arrow on phones).")
    elif not jobs:
        st.info("Nothing new to scan. Upload a new bill first.")
    else:
        scan(api_key, jobs)
        st.rerun()

for r in results.values():
    if r["invoice"]:
        st.success(f"✅ {r['file']} — Done in {r['seconds']:.1f}s")
    else:
        st.error(f"❌ {r['file']} — Failed after {r['seconds']:.1f}s: {r['error']}")

st.header("3️⃣ Review & Download / راجع ونزّل")
summary, items = build_tables(results.values())
if summary.empty:
    st.info("📄 No results yet. Upload a bill above, then press **Scan Invoices**.")
else:
    money = {}
    for total, currency in zip(summary["Total / المجموع"], summary["Currency / العملة"]):
        if pd.notna(total):
            code = str(currency or "?").strip().upper()
            money[code] = money.get(code, 0) + total
    amounts = [f"{v:,.2f} {k}" for k, v in money.items()]
    k1, k2, k3 = st.columns(3)
    k1.metric("Total Invoices / الفواتير", len(summary), border=True)
    k2.metric("Total Amount / المبلغ", amounts[0] if len(amounts) == 1 else "Mixed" if amounts else "—", border=True)
    k3.metric("Issues Found / مشاكل", int((summary["Status"] != "✅ OK").sum()), border=True)
    if len(amounts) > 1:
        st.write("**Totals by currency:** " + " · ".join(amounts))
    st.download_button("⬇️ Download Excel Report (.xlsx)", make_excel(summary, items),
                       "invoice_report.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    st.subheader("Invoices / الفواتير")
    show_table(summary)
    if not items.empty:
        st.subheader("Items / الأصناف")
        show_table(items)
