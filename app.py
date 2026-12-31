"""مدقق الفواتير الذكي — Run: streamlit run app.py"""
import hashlib, html, io, re, time, unicodedata
from datetime import date

import streamlit as st
from google import genai
from google.genai import errors, types
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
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
Currency as USD, SYP, TRY or EUR when clear.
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
                status.info(f"⏳ الخادم مشغول، نعيد المحاولة بعد {wait} ثوانٍ")
                time.sleep(wait)
    status.info("🔁 نجرب طريقة احتياطية…")
    return ask_gemini(client, *FALLBACK, data, mime)


def friendly(error):
    code = getattr(error, "code", None)
    if code == 429:
        return "وصلت إلى حد الاستخدام المجاني. انتظر قليلاً ثم أعد المحاولة."
    if code in (400, 401, 403) and "key" in str(error).lower():
        return "مفتاح التشغيل غير صحيح."
    if is_temporary(error):
        return "الخادم مشغول أو الاتصال ضعيف. أعد المحاولة."
    return "تعذرت قراءة الملف. جرّب صورة أوضح."


def scan(api_key, jobs):
    """jobs = {file_hash: (file_name, file_bytes)}. Saves each result immediately."""
    client = genai.Client(api_key=api_key, http_options=types.HttpOptions(timeout=60_000))
    bar, status = st.progress(0.0), st.empty()
    for i, (key, (name, data)) in enumerate(jobs.items()):
        if i:
            time.sleep(PAUSE)
        status.info(f"🔎 جارٍ فحص الفاتورة {i + 1} من {len(jobs)}")
        start = time.time()
        try:
            invoice = read_with_retry(client, *prepare(data, name), status)
            result = {"file": name, "invoice": invoice}
        except Exception as error:
            result = {"file": name, "invoice": None, "data": data, "error": friendly(error)}
        result["seconds"] = time.time() - start
        st.session_state.results[key] = result
        bar.progress((i + 1) / len(jobs))


# ---------- Checks ----------
OK, DUP, ERR, CHECK = "سليمة", "مكررة", "خطأ حساب", "تحتاج مراجعة"
HEADERS = ["الحالة", "المورد", "رقم الفاتورة", "التاريخ", "المبلغ المكتوب", "المبلغ الصحيح", "ملاحظة"]
ITEM_HEADERS = ["الحالة", "المورد", "الصنف", "الكمية", "سعر الوحدة", "الإجمالي المكتوب", "الصحيح"]
CURRENCIES = {"usd": "دولار", "$": "دولار", "دولار": "دولار", "syp": "ليرة سورية", "ل.س": "ليرة سورية",
              "ليرة سورية": "ليرة سورية", "try": "ليرة تركية", "tl": "ليرة تركية", "₺": "ليرة تركية",
              "ليرة تركية": "ليرة تركية", "eur": "يورو", "€": "يورو", "يورو": "يورو"}


def differs(a, b):
    return abs(a - b) > TOLERANCE + 1e-9


def normalize(text):
    """Same name written slightly differently (أ/ا, ة/ه, spaces, case) should match."""
    text = unicodedata.normalize("NFKD", text or "").casefold()
    text = "".join(c for c in text if not unicodedata.combining(c) and c != "ـ")
    return " ".join(text.translate(str.maketrans("ةىٱ٠١٢٣٤٥٦٧٨٩", "هيا0123456789")).split())


def signed(x):
    return f"\u200e{x:+,.2f}\u200e"     # keeps + and - on the correct side in Arabic


def build_rows(results):
    rows, items, seen = [], [], set()
    for inv in (r["invoice"] for r in results if r["invoice"]):
        extra = (inv.tax or 0) - abs(inv.discount or 0)
        lines, bad, missing, best = [], [], False, []
        for i, x in enumerate(inv.line_items, 1):
            expected = None if None in (x.quantity, x.unit_price) else x.quantity * x.unit_price
            state = OK
            if expected is None or x.line_total is None:
                state, missing = CHECK, True
            elif differs(expected, x.line_total):
                state = ERR
                bad.append((i, x.line_total - expected))
            best.append(expected if expected is not None else x.line_total)
            lines.append((x, expected, state))

        true_total = sum(best) + extra if best and None not in best else None
        final = inv.final_total
        total_wrong = final is not None and true_total is not None and differs(final, true_total)
        printed = [x.line_total for x in inv.line_items]
        if final is not None and printed and None not in printed:
            total_wrong = total_wrong or differs(final, sum(printed) + extra)

        supplier = normalize(inv.supplier_name)
        number = normalize(inv.invoice_number).replace(" ", "")
        key = (supplier, number) if supplier and number else None
        if key in seen:
            status, note = DUP, "فاتورة مكررة"
        elif bad or total_wrong:
            status = ERR
            if bad:
                i, line_diff = bad[0]
                diff = final - true_total if total_wrong and None not in (final, true_total) else line_diff
                diff = diff if differs(diff, 0) else line_diff
                note = f"فرق {signed(diff)} — خطأ في الصنف {i}" + (" وغيره" if len(bad) > 1 else "")
            else:
                gap = final - true_total if true_total is not None and differs(final, true_total) \
                    else final - sum(printed) - extra
                note = f"فرق {signed(gap)} — خطأ في المجموع"
        elif missing or final is None or not lines or not key:
            status, note = CHECK, "بيانات ناقصة، راجع الورقة"
        else:
            status, note = OK, ""
        if key:
            seen.add(key)

        raw = (inv.currency or "").strip()
        currency = CURRENCIES.get(raw.casefold(), raw or "غير محددة")
        rows.append({"values": [status, inv.supplier_name, inv.invoice_number, inv.invoice_date,
                                final, true_total, note], "currency": currency})
        for x, expected, state in lines:
            items.append([DUP if status == DUP else state, inv.supplier_name, x.item_name,
                          x.quantity, x.unit_price, x.line_total, expected])
    return rows, items


def net_totals(rows):
    totals = {}
    for r in rows:
        status, amount = r["values"][0], r["values"][4]
        totals.setdefault(r["currency"], 0)
        if status != DUP and amount is not None:
            totals[r["currency"]] += amount
    return totals


# ---------- Excel report ----------
NAVY = "1B365D"
COLORS = {OK: ("E8F5E9", "1B5E20"), DUP: ("FFF8E1", "8D6E00"),
          ERR: ("FDECEA", "922B21"), CHECK: ("FFF3E0", "8A4B08")}
LINE = Border(bottom=Side(style="thin", color="E2E8F0"))


def put(ws, row, col, value, fill=None, color="1F2937", bold=False, size=12,
        align="right", fmt=None, formula=False):
    cell = ws.cell(row, col)
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell.value = value
    if cell.data_type == "f" and not formula:     # invoice text must never run as a formula
        cell.data_type = "s"
    cell.font = Font(name="Arial", size=size, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True, readingOrder=2)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        cell.number_format = fmt
    return cell


def sheet_setup(ws, title, headers, widths):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    for row in (1, 2):
        ws.row_dimensions[row].height = 24
        for col in range(1, 8):
            put(ws, row, col, None, NAVY)
    ws.merge_cells("A1:E2")
    ws.merge_cells("F1:G2")
    put(ws, 1, 1, title, NAVY, "FFFFFF", True, 18, "center")
    put(ws, 1, 6, f"{date.today():%d/%m/%Y}", NAVY, "FFFFFF", align="center")
    ws.row_dimensions[4].height = 26
    for col, (name, width) in enumerate(zip(headers, widths), 1):
        put(ws, 4, col, name, NAVY, "FFFFFF", True, align="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.3


def fit_row(ws, r, values, widths):
    lines = max(1 + len(str(v)) // (w - 6) for v, w in zip(values, widths) if isinstance(v, str)) \
        if any(isinstance(v, str) for v in values) else 1
    ws.row_dimensions[r].height = max(22, 18 * lines)


def make_excel(rows, items):
    wb = Workbook()
    ws = wb.active
    ws.title = "ملخص الفواتير"
    widths = [18, 30, 20, 18, 24, 24, 42]
    sheet_setup(ws, "تقرير تدقيق الفواتير", HEADERS, widths)
    currencies = sorted({r["currency"] for r in rows})
    mixed = len(currencies) > 1
    for i, row in enumerate(rows):
        r, values = 5 + i, row["values"]
        status = values[0]
        for col, value in enumerate(values, 1):
            fill, color = ("F8FAFC" if i % 2 else "FFFFFF"), "1F2937"
            if col == 1 or (col == 7 and status != OK):
                fill, color = COLORS[status]
            fmt = None
            if col in (5, 6):
                fmt = f'#,##0.00 "{row["currency"].replace(chr(34), "")}"' if mixed else "#,##0.00"
            put(ws, r, col, value, fill, color, col == 1, fmt=fmt,
                align="center" if col in (1, 3, 4) else "right").border = LINE
        put(ws, r, 8, row["currency"])         # hidden helper for the totals
        fit_row(ws, r, values, widths)
    ws.column_dimensions["H"].hidden = True
    last = 4 + len(rows)
    ws.auto_filter.ref = f"A4:G{last}"

    r = last + 2
    for code in currencies:
        if mixed:
            key = code.replace("~", "~~").replace("*", "~*").replace("?", "~?").replace('"', '""')
            formula = f'=SUMIFS(E5:E{last},H5:H{last},"{key}",A5:A{last},"<>{DUP}")'
        else:
            formula = f'=SUMIF(A5:A{last},"<>{DUP}",E5:E{last})'
        ws.merge_cells(f"A{r}:D{r}")
        put(ws, r, 1, f"إجمالي الفواتير (بدون المكرر) — {code}", "E0F2FE", NAVY, True, 13)
        put(ws, r, 5, formula, "E0F2FE", NAVY, True, 13, fmt="#,##0.00", formula=True)
        ws.row_dimensions[r].height = 26
        r += 1
    ws.print_area = f"A1:G{r}"

    ws = wb.create_sheet("تفاصيل الأصناف")
    widths = [18, 30, 40, 14, 18, 24, 20]
    sheet_setup(ws, "تفاصيل الأصناف", ITEM_HEADERS, widths)
    for i, values in enumerate(items):
        r, status = 5 + i, values[0]
        for col, value in enumerate(values, 1):
            fill, color = ("F8FAFC" if i % 2 else "FFFFFF"), "1F2937"
            if col == 1:
                fill, color = COLORS[status]
            wrong = col == 7 and None not in (values[5], values[6]) and differs(values[5], values[6])
            if wrong:
                fill, color = COLORS[ERR]
            fmt = "#,##0.00" if col >= 5 else None
            if col == 4 and value is not None:
                fmt = "#,##0" if float(value).is_integer() else "#,##0.##"
            if col == 7:
                value = f'=IF(COUNT(D{r},E{r})=2,D{r}*E{r},"")'
            put(ws, r, col, value, fill, color, col == 1, fmt=fmt, formula=col == 7,
                align="center" if col == 1 else "right").border = LINE
        fit_row(ws, r, values, widths)
    ws.auto_filter.ref = f"A4:G{max(4, 4 + len(items))}"

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ---------- Page ----------
CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700&display=swap');
.stApp {direction:rtl; text-align:right;}
.stApp h1, .stApp h2, .stApp p, .stApp label, .stApp input, .stApp summary, .stApp td, .stApp th,
.stApp .card div {font-family:'Cairo','Tajawal','Segoe UI',Arial,sans-serif;}
[data-testid="stToolbar"], [data-testid="InputInstructions"] {display:none;}
.block-container {max-width:1000px;}
.stApp h1 {color:inherit; font-size:1.9rem; text-align:right;}
.stButton button, .stDownloadButton button {min-height:44px; border-radius:10px;}
.stButton button p, .stDownloadButton button p {font-size:1.05rem; font-weight:700;}
.stButton button[kind="primary"] {background:#1B365D; border-color:#1B365D; color:#fff;}
.stDownloadButton button {background:#4F7D63; border-color:#4F7D63; color:#fff;}
/* Arabic text inside the upload box */
[data-testid="stFileUploaderDropzoneInstructions"] {display:none;}
[data-testid="stFileUploaderDropzone"] button {font-size:0;}
[data-testid="stFileUploaderDropzone"] button * {display:none;}
[data-testid="stFileUploaderDropzone"] button::after {content:"اختر الفواتير"; font-size:1rem;}
.cards {display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:12px; margin:16px 0;}
.card {border:1px solid rgba(128,128,128,.3); border-radius:12px; padding:14px; text-align:center;}
.card div:first-child {opacity:.7;} .card div:last-child {font-size:1.6rem; font-weight:700;}
.wrap {overflow-x:auto; margin-bottom:16px;}
table.inv {width:100%; border-collapse:collapse;}
table.inv th, table.inv td {padding:12px 10px; border-bottom:1px solid rgba(128,128,128,.3); text-align:right;}
tr.ok td:first-child {background:rgba(46,125,50,.16);}
tr.dup {background:rgba(245,180,0,.14);} tr.err {background:rgba(200,50,40,.14);}
tr.chk {background:rgba(230,120,0,.14);}
</style>"""


def cards(data):
    st.markdown("<div class='cards'>" + "".join(
        f"<div class='card'><div>{k}</div><div>{v}</div></div>" for k, v in data) + "</div>",
        unsafe_allow_html=True)


def show_table(rows):
    def cell(v):
        if v is None or v == "":
            return "—"
        return html.escape(f"{v:,.2f}" if isinstance(v, float) else str(v))

    kinds = {OK: "ok", DUP: "dup", ERR: "err", CHECK: "chk"}
    heads = HEADERS[:]
    if len({r["currency"] for r in rows}) > 1:
        heads.append("العملة")
    body = ""
    for r in rows:
        values = r["values"] + ([r["currency"]] if len(heads) > 7 else [])
        body += f"<tr class='{kinds[values[0]]}'>" + "".join(f"<td>{cell(v)}</td>" for v in values) + "</tr>"
    head = "".join(f"<th>{h}</th>" for h in heads)
    st.markdown(f"<div class='wrap'><table class='inv'><tr>{head}</tr>{body}</table></div>", unsafe_allow_html=True)


st.set_page_config(page_title="مدقق الفواتير", page_icon="🧾", layout="centered")
st.markdown(CSS, unsafe_allow_html=True)
st.session_state.setdefault("results", {})
st.session_state.setdefault("uploader", 0)

st.title("مدقق الفواتير الذكي")
st.write("ارفع صور الفواتير واكتشف الأخطاء والمكرر خلال ثوانٍ")

with st.expander("⚙️ الإعدادات"):
    api_key = st.text_input("مفتاح التشغيل", type="password").strip()
if not api_key:
    try:
        api_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        api_key = ""
key_ok = bool(re.fullmatch(r"[A-Za-z0-9_\-.]+", api_key))
if api_key and not key_ok:
    st.warning("المفتاح الملصق غير صحيح: فيه مسافات أو حروف غريبة. انسخه من جديد.")

files = st.file_uploader("صور الفواتير أو ملفات PDF (فاتورة واحدة في كل ملف)",
                         type=["jpg", "jpeg", "png", "pdf"], accept_multiple_files=True,
                         key=f"up{st.session_state.uploader}")
uploads = {hashlib.sha256(f.getvalue()).hexdigest(): (f.name, f.getvalue()) for f in files or []}
if files and len(uploads) < len(files):
    st.warning("رفعت الملف نفسه أكثر من مرة، وسيُحسب مرة واحدة.")

results = st.session_state.results
failed = {k: (r["file"], r["data"]) for k, r in results.items() if not r["invoice"]}
scan_clicked = st.button("فحص الفواتير", type="primary", width="stretch")
retry_clicked = bool(failed) and st.button("إعادة فحص الفواتير التي تعذرت", width="stretch")

if scan_clicked or retry_clicked:
    jobs = failed if retry_clicked else {
        k: v for k, v in uploads.items() if not results.get(k, {}).get("invoice")}
    if not key_ok:
        st.error("أدخل مفتاح تشغيل صحيحاً من ⚙️ الإعدادات.")
    elif not jobs:
        st.info("لا توجد فواتير جديدة للفحص.")
    else:
        scan(api_key, jobs)
        st.rerun()

for number, r in enumerate(results.values(), 1):
    if not r["invoice"]:
        st.error(f"الفاتورة {number}: {r['error']}")

rows, items = build_rows(results.values())
if not rows:
    st.info("📄 ابدأ برفع فاتورة، ثم اضغط «فحص الفواتير».")
else:
    statuses = [r["values"][0] for r in rows]
    totals = net_totals(rows)
    cards([("عدد الفواتير", len(rows)), ("سليمة", statuses.count(OK)),
           ("بها خطأ", statuses.count(ERR) + statuses.count(CHECK)),
           ("المبلغ الصافي للدفع", "<br>".join(f"{v:,.2f} {html.escape(c)}" for c, v in totals.items()))])
    show_table(rows)
    st.download_button("تحميل تقرير الإكسل", make_excel(rows, items), "تقرير_الفواتير.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    st.caption("زمن الفحص: " + " · ".join(
        f"{r['seconds']:.1f} ث" for r in results.values() if r["invoice"]))

if results and st.button("مسح الكل"):
    st.session_state.results = {}
    st.session_state.uploader += 1
    st.rerun()
