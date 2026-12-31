"""Invoice Checker & Excel Helper | مدقق الفواتير
Run:  streamlit run app.py
"""
import hashlib, html, io, re, time
from datetime import date

import pandas as pd
import streamlit as st
from google import genai
from google.genai import errors, types
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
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
OK, DUP, ERR, CHECK = "✅ OK", "⚠️ Duplicate", "❌ Error", "⚠️ Check"


def differs(a, b):
    return abs(a - b) > TOLERANCE + 1e-9


def number_key(text):
    return re.sub(r"\s+", "", text or "").upper()


def check_line(x):
    """Return (expected_line_total, line_diff, status)."""
    expected = None if None in (x.quantity, x.unit_price) else x.quantity * x.unit_price
    if expected is None or x.line_total is None:
        return expected, None, CHECK
    diff = x.line_total - expected
    return expected, diff, ERR if differs(x.line_total, expected) else OK


def build_tables(results):
    summary, items, seen = [], [], {}
    for r in (r for r in results if r["invoice"]):     # scan order: first one is the original
        inv, errs, warns, lines = r["invoice"], [], [], []
        for i, x in enumerate(inv.line_items, 1):
            expected, diff, state = check_line(x)
            lines.append((x, expected, diff, state))
            if state == CHECK:
                warns.append(f"Line {i}: missing number | رقم ناقص")
            elif state == ERR:
                errs.append(f"Line {i}: {x.quantity:,g} × {x.unit_price:,.2f} = {expected:,.2f} "
                            f"(printed {x.line_total:,.2f}, diff {diff:+,.2f}) | فرق {diff:+,.2f}")

        extra = (inv.tax or 0) - abs(inv.discount or 0)
        printed = [x.line_total for x in inv.line_items]
        best = [e if e is not None else x.line_total for x, e, _, _ in lines]
        true_total = sum(best) + extra if best and None not in best else None
        final, diff = inv.final_total, None
        if not lines:
            warns.append("No items found | لا توجد أصناف")
        if final is None:
            warns.append("Total missing | المجموع مفقود")
        else:
            if printed and None not in printed and differs(final, sum(printed) + extra):
                gap = final - sum(printed) - extra
                errs.append(f"Items add to {sum(printed) + extra:,.2f}, invoice total {final:,.2f} "
                            f"(diff {gap:+,.2f}) | فرق المجموع {gap:+,.2f}")
            if true_total is not None:
                diff = final - true_total
                if differs(final, true_total):
                    errs.append(f"Correct total {true_total:,.2f} (diff {diff:+,.2f}) | الصحيح {true_total:,.2f}")

        number, supplier = number_key(inv.invoice_number), (inv.supplier_name or "").strip()
        if not number:
            warns.append("No invoice number | لا يوجد رقم")
        duplicate = bool(number) and number in seen
        if duplicate:
            first_supplier, first_file = seen[number]
            note = f"Repeat of {first_file} | فاتورة مكررة"
            if supplier.casefold() != first_supplier.casefold():
                note += " — DIFFERENT supplier, verify! | مورد مختلف، تأكد"
            warns.insert(0, note)
        elif number:
            seen[number] = (supplier, r["file"])

        status = DUP if duplicate else ERR if errs else CHECK if warns else OK
        summary.append({
            "Status": status, "Supplier / المورد": inv.supplier_name,
            "Invoice No / رقم الفاتورة": inv.invoice_number, "Date / التاريخ": inv.invoice_date,
            "Total / المجموع": final, "Currency / العملة": (inv.currency or "?").strip().upper(),
            "True Total / الصحيح": true_total, "Diff / الفرق": diff,
            "Notes / ملاحظات": "\n".join(errs + warns), "File": r["file"],
        })
        for x, expected, line_diff, state in lines:
            items.append({
                "Status": DUP if duplicate else state, "Invoice No / رقم الفاتورة": inv.invoice_number,
                "Supplier / المورد": inv.supplier_name, "Item / الصنف": x.item_name,
                "Qty / الكمية": x.quantity, "Unit Price / السعر": x.unit_price,
                "Printed Total / المطبوع": x.line_total, "Expected Total / الصحيح": expected,
                "Diff / الفرق": line_diff, "File": r["file"],
            })
    columns = ["Status", "Invoice No / رقم الفاتورة", "Supplier / المورد", "Item / الصنف", "Qty / الكمية",
               "Unit Price / السعر", "Printed Total / المطبوع", "Expected Total / الصحيح", "Diff / الفرق", "File"]
    return pd.DataFrame(summary), pd.DataFrame(items, columns=columns)


# ---------- Excel report ----------
NAVY, MONEY = "1B365D", "#,##0.00"
COLORS = {OK: ("E8F5E9", "1B5E20"), DUP: ("FFF8E1", "8D6E00"),
          ERR: ("FDECEA", "922B21"), CHECK: ("FDECEA", "922B21")}
LINE = Border(bottom=Side(style="thin", color="E2E8F0"))


def put(ws, ref, value, fill=None, color="1F2937", bold=False, size=11, align="left", fmt=None, formula=False):
    cell = ws[ref]
    if isinstance(value, float) and pd.isna(value):
        value = None
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell.value = value
    if cell.data_type == "f" and not formula:     # invoice text must never run as a formula
        cell.data_type = "s"
    arabic = not formula and bool(re.match(r"\s*[\u0600-\u06FF]", str(value or "")))  # starts in Arabic
    if arabic and align == "left":
        align = "right"
    cell.font = Font(name="Calibri", size=size, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        cell.number_format = fmt
    return cell


def banner(ws, title):
    for row in (1, 2):
        ws.row_dimensions[row].height = 24
        for col in range(1, 11):
            ws.cell(row, col).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells("A1:H2")
    ws.merge_cells("I1:J2")
    put(ws, "A1", title, NAVY, "FFFFFF", True, 18)
    put(ws, "I1", date.today().strftime("%d %b %Y"), NAVY, "FFFFFF", align="right")


def table(ws, df, top, money, centered):
    """Header at row `top`, data below. Returns the last data row."""
    ws.row_dimensions[top].height = 25.5          # 34px
    for c, name in enumerate(df.columns, 1):
        put(ws, f"{get_column_letter(c)}{top}", name, NAVY, "FFFFFF", True, align="center")
    for i, row in enumerate(df.itertuples(index=False)):
        r = top + 1 + i
        zebra = "F8FAFC" if i % 2 else "FFFFFF"
        status_fill, status_color = COLORS[row[0]]
        for c, (name, value) in enumerate(zip(df.columns, row), 1):
            fill, color, fmt = zebra, "1F2937", None
            align = "center" if name in centered else "left"
            if name in money:
                align, fmt = "right", MONEY
            if name.startswith("Qty"):
                align = "right"
                fmt = "#,##0" if pd.notna(value) and float(value).is_integer() else "#,##0.##"
            if c == 1:
                fill, color, align = status_fill, status_color, "center"
            elif row[0] != OK and name.startswith(("Notes", "Diff")):
                fill, color = status_fill, status_color
            put(ws, f"{get_column_letter(c)}{r}", value, fill, color, c == 1, align=align, fmt=fmt).border = LINE
    return top + len(df)


def finish(ws, df, top, last):
    """Widths, row heights, filter, freeze, print setup."""
    widths = []
    for c, name in enumerate(df.columns, 1):
        longest = max([len(name)] + [len(line) for v in df[name] if pd.notna(v)
                                     for line in str(v).split("\n")])
        widths.append(min(max(longest + 4, 16), 60))
        ws.column_dimensions[get_column_letter(c)].width = widths[-1]
    for i, row in enumerate(df.itertuples(index=False)):
        lines = 1
        for name, value, width in zip(df.columns, row, widths):
            if name.startswith(("Notes", "Item", "Supplier", "File")) and pd.notna(value):
                lines = max(lines, sum(1 + len(t) // int(width - 3) for t in str(value).split("\n")))
        ws.row_dimensions[top + 1 + i].height = max(19.5, 16 * lines)   # at least 26px
    ws.auto_filter.ref = f"A{top}:J{max(last, top)}"
    ws.freeze_panes = f"A{top + 1}"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.print_title_rows = f"{top}:{top}"


def total_row(ws, r, label, formula, fill="F1F5F9", color="1F2937"):
    ws.merge_cells(f"A{r}:D{r}")
    put(ws, f"A{r}", label, fill, color, True)
    put(ws, f"E{r}", formula, fill, color, True, 12, "right", MONEY, formula=True)
    ws.row_dimensions[r].height = 22


def make_excel(summary, items):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    banner(ws, "Invoice Audit Report  |  تقرير تدقيق الفواتير")
    top = 7
    last = table(ws, summary, top,
                 money={"Total / المجموع", "True Total / الصحيح", "Diff / الفرق"},
                 centered={"Invoice No / رقم الفاتورة", "Date / التاريخ", "Currency / العملة"})
    status, total, cur = (f"{x}{top + 1}:{x}{last}" for x in "AEF")
    for r in range(top + 1, last + 1):
        ws[f"H{r}"] = f'=IF(COUNT(E{r},G{r})=2,E{r}-G{r},"")'

    currencies = sorted(summary["Currency / العملة"].unique())
    net = f'=SUMIF({status},"<>{DUP}",{total})' if len(currencies) == 1 else "Mixed ↓"
    cards = [("Total Invoices | الفواتير", f"=COUNTA({status})", "EEF2FF"),
             ("OK | سليمة", f'=COUNTIF({status},"{OK}")', "E8F5E9"),
             ("Duplicates | مكررة", f'=COUNTIF({status},"{DUP}")', "FFF8E1"),
             ("Math Errors | أخطاء", f'=COUNTIF({status},"{ERR}")', "FDECEA"),
             ("Net Payable | الصافي", net, "E0F2FE")]
    edge = Side(style="thin", color="CBD5E1")
    for i, (label, formula, tint) in enumerate(cards):
        a, b = get_column_letter(2 * i + 1), get_column_letter(2 * i + 2)
        for r in (4, 5):
            for col in (a, b):
                ws[f"{col}{r}"].fill = PatternFill("solid", fgColor=tint)
                ws[f"{col}{r}"].border = Border(left=edge if col == a else None, right=edge if col == b else None,
                                                top=edge if r == 4 else None, bottom=edge if r == 5 else None)
            ws.merge_cells(f"{a}{r}:{b}{r}")
        put(ws, f"{a}4", label, tint, "64748B", size=10, align="center")
        put(ws, f"{a}5", formula, tint, NAVY, True, 20, "center",
            MONEY if i == 4 else "0", formula=formula.startswith("="))
    ws.row_dimensions[4].height, ws.row_dimensions[5].height = 20, 34

    r = last + 2
    for code in currencies:     # different currencies are never added together
        if len(currencies) == 1:
            gross, dup, pay, tag = f"=SUM({total})", f'=SUMIF({status},"{DUP}",{total})', net, ""
        else:
            key = code.replace("~", "~~").replace("?", "~?").replace("*", "~*").replace('"', '""')
            gross = f'=SUMIFS({total},{cur},"{key}")'
            dup = f'=SUMIFS({total},{cur},"{key}",{status},"{DUP}")'
            pay = f'=SUMIFS({total},{cur},"{key}",{status},"<>{DUP}")'
            tag = f" ({code})"
        total_row(ws, r, f"Gross Total | الإجمالي{tag}", gross)
        total_row(ws, r + 1, f"Duplicate Amount Excluded | المكرر المستبعد{tag}", dup, "FFF8E1", "8D6E00")
        total_row(ws, r + 2, f"Net Total to Pay | الصافي للدفع{tag}", pay, "E0F2FE", NAVY)
        r += 4
    finish(ws, summary, top, last)

    ws = wb.create_sheet("Item Details")
    banner(ws, "Item Details  |  تفاصيل الأصناف")
    top = 4
    last = table(ws, items, top,
                 money={"Unit Price / السعر", "Printed Total / المطبوع", "Expected Total / الصحيح", "Diff / الفرق"},
                 centered={"Invoice No / رقم الفاتورة"})
    for r in range(top + 1, last + 1):
        ws[f"H{r}"] = f'=IF(COUNT(E{r},F{r})=2,E{r}*F{r},"")'
        ws[f"I{r}"] = f'=IF(COUNT(G{r},H{r})=2,G{r}-H{r},"")'
    finish(ws, items, top, last)
    if last > top:
        r = last + 2
        ws.merge_cells(f"A{r}:F{r}")
        mixed = len(currencies) > 1
        put(ws, f"A{r}", "Mixed currencies — see Summary totals | عملات مختلفة" if mixed
            else "Totals (without duplicates) | المجموع بدون المكرر", "E0F2FE", NAVY, True)
        for col in "GHI":
            if not mixed:
                put(ws, f"{col}{r}", f'=SUMIF(A{top+1}:A{last},"<>{DUP}",{col}{top+1}:{col}{last})',
                    "E0F2FE", NAVY, True, align="right", fmt=MONEY, formula=True)
        ws.row_dimensions[r].height = 22

    buffer = io.BytesIO()
    wb.save(buffer)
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
table.inv th, table.inv td {white-space:pre-line; padding:14px 12px; border:1px solid rgba(128,128,128,.35); text-align:start;}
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
    payable = summary[summary["Status"] != DUP]
    for total, code in zip(payable["Total / المجموع"], payable["Currency / العملة"]):
        if pd.notna(total):
            money[code] = money.get(code, 0) + total
    amounts = [f"{v:,.2f} {k}" for k, v in money.items()]
    k1, k2, k3 = st.columns(3)
    k1.metric("Total Invoices / الفواتير", len(summary), border=True)
    k2.metric("Net to Pay / الصافي", amounts[0] if len(amounts) == 1 else "Mixed" if amounts else "—", border=True)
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
