# analytics.py
import os
from datetime import datetime
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 3 separate Excel files ────────────────────────────────────────────────────
INVOICE_FILE = "invoices_log.xlsx"
EMAIL_FILE   = "emails_log.xlsx"
REPORT_FILE  = "reports_log.xlsx"

# ── Column definitions ────────────────────────────────────────────────────────
INVOICE_COLS = [
    "Date Saved", "Time",
    "Invoice Number", "Invoice Date", "Due Date",
    "Seller Name", "Seller Address", "Seller GSTIN",
    "Buyer Name",  "Buyer Address",  "Buyer GSTIN",
    "Item Description", "Quantity", "Unit Price",
    "Subtotal (Pre-Tax)", "GST / Tax Rate", "GST / Tax Amount", "Total Amount Due",
    "Payment Method", "Bank Details / UPI",
    "Summary"
]
INVOICE_WIDTHS = [13,9, 18,14,14, 24,30,20, 24,30,20, 32,10,14, 18,16,18,20, 18,28, 55]

EMAIL_COLS = [
    "Date Saved", "Time",
    "From (Sender)", "To (Recipient)", "CC",
    "Date Sent", "Subject", "Priority",
    "Key People Mentioned", "Organization",
    "Action Required", "Deadline",
    "Attachments Mentioned", "Email Body Summary",
    "Summary"
]
EMAIL_WIDTHS = [13,9, 28,28,20, 14,32,12, 26,24, 32,16, 22,44, 55]

REPORT_COLS = [
    "Date Saved", "Time",
    "Report Title", "Company / Organization", "Report Period",
    "Prepared By", "Date of Report",
    "Revenue / Sales", "Profit / Loss", "Growth Rate",
    "Key KPIs", "Top Performing Segment",
    "Risks / Challenges", "Recommendations", "Conclusion",
    "Summary"
]
REPORT_WIDTHS = [13,9, 30,26,16, 20,16, 20,18,14, 32,24, 32,32,42, 55]

# ── Styling ───────────────────────────────────────────────────────────────────
def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color)

def _border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

# Theme per file: (header_hex, row_odd, row_even)
THEMES = {
    "invoice": ("1B6B2F", "E8F5E9", "F5FBF5"),   # green
    "email":   ("0D47A1", "E3F2FD", "F0F7FF"),   # blue
    "report":  ("4A148C", "F3E5F5", "FAF0FF"),   # purple
}

def _style_header(ws, headers, widths, hdr_hex):
    ws.append(headers)
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c)
        cell.value     = h
        cell.fill      = _fill(hdr_hex)
        cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        cell.alignment = CENTER
        cell.border    = _border()
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

def _style_data_row(ws, row_num, ncols, fill_hex):
    fill = _fill(fill_hex)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row_num, column=c)
        cell.fill      = fill
        cell.font      = Font(name="Arial", size=10)
        cell.alignment = CENTER if c <= 2 else LEFT
        cell.border    = _border()

# ── Parse extraction text ─────────────────────────────────────────────────────
def _parse(text: str, fields: list) -> dict:
    result = {f: "Not Found" for f in fields}
    lines  = (text or "").splitlines()
    for line in lines:
        stripped = line.strip()
        for field in fields:
            if stripped.lower().startswith(field.lower() + ":"):
                val = stripped.split(":", 1)[1].strip()
                result[field] = val if val else "Not Found"
                break
    return result

def _parse_category(classification_text: str) -> str:
    for line in (classification_text or "").splitlines():
        if line.strip().lower().startswith("category:"):
            return line.split(":", 1)[1].strip()
    return "Other"

def _doc_type(category: str) -> str:
    c = category.lower()
    if "invoice" in c:           return "invoice"
    if "email" in c:             return "email"
    if "report" in c:            return "report"
    return "other"

# ── Build typed data rows ─────────────────────────────────────────────────────
def _invoice_row(now, extraction, summary):
    f = _parse(extraction, [
        "Invoice Number", "Invoice Date", "Due Date",
        "Seller Name", "Seller Address", "Seller GSTIN",
        "Buyer Name",  "Buyer Address",  "Buyer GSTIN",
        "Item Description", "Quantity", "Unit Price",
        "Subtotal", "GST / Tax Rate", "GST / Tax Amount", "Total Amount Due",
        "Payment Method", "Bank Details / UPI"
    ])
    return [
        now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
        f["Invoice Number"],   f["Invoice Date"],     f["Due Date"],
        f["Seller Name"],      f["Seller Address"],   f["Seller GSTIN"],
        f["Buyer Name"],       f["Buyer Address"],    f["Buyer GSTIN"],
        f["Item Description"], f["Quantity"],         f["Unit Price"],
        f["Subtotal"],         f["GST / Tax Rate"],   f["GST / Tax Amount"], f["Total Amount Due"],
        f["Payment Method"],   f["Bank Details / UPI"],
        summary
    ]

def _email_row(now, extraction, summary):
    f = _parse(extraction, [
        "From", "To", "CC", "Date Sent", "Subject", "Priority",
        "Key People", "Organization", "Action Required",
        "Deadline", "Attachments", "Email Summary"
    ])
    return [
        now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
        f["From"],              f["To"],                f["CC"],
        f["Date Sent"],         f["Subject"],           f["Priority"],
        f["Key People"],        f["Organization"],
        f["Action Required"],   f["Deadline"],
        f["Attachments"],       f["Email Summary"],
        summary
    ]

def _report_row(now, extraction, summary):
    f = _parse(extraction, [
        "Report Title", "Company", "Report Period", "Prepared By", "Date",
        "Revenue", "Profit / Loss", "Growth Rate", "Key KPIs",
        "Top Segment", "Risks", "Recommendations", "Conclusion"
    ])
    return [
        now.strftime("%Y-%m-%d"), now.strftime("%H:%M:%S"),
        f["Report Title"],  f["Company"],       f["Report Period"],
        f["Prepared By"],   f["Date"],
        f["Revenue"],       f["Profit / Loss"], f["Growth Rate"],
        f["Key KPIs"],      f["Top Segment"],
        f["Risks"],         f["Recommendations"], f["Conclusion"],
        summary
    ]

# ── Append to correct Excel file ──────────────────────────────────────────────
def _append_to_excel(filepath, sheet_name, cols, widths, hdr_hex, odd_hex, even_hex, row_data):
    if not os.path.exists(filepath):
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        _style_header(ws, cols, widths, hdr_hex)
    else:
        wb = load_workbook(filepath)
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    next_row = ws.max_row + 1
    for c, val in enumerate(row_data, 1):
        ws.cell(row=next_row, column=c, value=val)

    fill_hex = odd_hex if next_row % 2 != 0 else even_hex
    _style_data_row(ws, next_row, len(cols), fill_hex)
    wb.save(filepath)

# ── Day-wise stats sheet (written into each file) ─────────────────────────────
def _rebuild_stats_sheet(filepath, sheet_name, data_sheet_name):
    wb = load_workbook(filepath)
    ws_data = wb[data_sheet_name]

    rows = list(ws_data.iter_rows(min_row=2, values_only=True))
    if not rows:
        wb.save(filepath)
        return

    # Count per date
    from collections import Counter
    date_counts = Counter(str(r[0]) for r in rows if r[0])

    STATS = "📊 Day-wise Stats"
    if STATS in wb.sheetnames:
        del wb[STATS]
    ws = wb.create_sheet(STATS)

    hdr = ["Date", "Documents Processed", "Cumulative Total"]
    ws.append(hdr)
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(row=1, column=c)
        cell.fill      = _fill("37474F")
        cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        cell.alignment = CENTER
        cell.border    = _border()
    for w, col in zip([16, 22, 18], "ABC"):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    cumulative = 0
    for i, (date, count) in enumerate(sorted(date_counts.items()), 2):
        cumulative += count
        alt = "ECEFF1" if i % 2 == 0 else "FFFFFF"
        for c, val in enumerate([date, count, cumulative], 1):
            cell = ws.cell(row=i, column=c, value=val)
            cell.fill      = _fill(alt)
            cell.font      = Font(name="Arial", size=10)
            cell.alignment = CENTER
            cell.border    = _border()

    wb.save(filepath)

# ── Public API ────────────────────────────────────────────────────────────────
def save_document_result(raw_text: str, results: dict) -> dict:
    """
    Save to the correct Excel file based on document type.
    Returns dict: {type: str, filepath: str}
    """
    now        = datetime.now()
    category   = results.get("category", "")
    if not category:
        category = _parse_category(results.get("classification", ""))

    doc_type   = _doc_type(category)
    extraction = results.get("extraction", "")
    summary    = results.get("summary", "").replace("\n", " ").strip()
    # Strip markdown bold markers from summary
    summary    = summary.replace("**", "")

    if doc_type == "invoice":
        row  = _invoice_row(now, extraction, summary)
        hdr, odd, even = THEMES["invoice"]
        _append_to_excel(INVOICE_FILE, "📑 Invoice Log",
                         INVOICE_COLS, INVOICE_WIDTHS,
                         hdr, odd, even, row)
        _rebuild_stats_sheet(INVOICE_FILE, "📊 Day-wise Stats", "📑 Invoice Log")
        return {"type": "invoice", "filepath": INVOICE_FILE}

    elif doc_type == "email":
        row  = _email_row(now, extraction, summary)
        hdr, odd, even = THEMES["email"]
        _append_to_excel(EMAIL_FILE, "📧 Email Log",
                         EMAIL_COLS, EMAIL_WIDTHS,
                         hdr, odd, even, row)
        _rebuild_stats_sheet(EMAIL_FILE, "📊 Day-wise Stats", "📧 Email Log")
        return {"type": "email", "filepath": EMAIL_FILE}

    elif doc_type == "report":
        row  = _report_row(now, extraction, summary)
        hdr, odd, even = THEMES["report"]
        _append_to_excel(REPORT_FILE, "📄 Report Log",
                         REPORT_COLS, REPORT_WIDTHS,
                         hdr, odd, even, row)
        _rebuild_stats_sheet(REPORT_FILE, "📊 Day-wise Stats", "📄 Report Log")
        return {"type": "report", "filepath": REPORT_FILE}

    else:
        # Save to whichever file is most appropriate or invoice as default
        return {"type": "other", "filepath": None}


def load_log(filepath: str, cols: list) -> pd.DataFrame:
    if not os.path.exists(filepath):
        return pd.DataFrame(columns=cols)
    try:
        wb   = load_workbook(filepath, data_only=True)
        ws   = wb.worksheets[0]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        df   = pd.DataFrame(rows, columns=cols)
        return df[df["Date Saved"].notna()]
    except Exception:
        return pd.DataFrame(columns=cols)

def load_invoice_log() -> pd.DataFrame:
    return load_log(INVOICE_FILE, INVOICE_COLS)

def load_email_log() -> pd.DataFrame:
    return load_log(EMAIL_FILE, EMAIL_COLS)

def load_report_log() -> pd.DataFrame:
    return load_log(REPORT_FILE, REPORT_COLS)
