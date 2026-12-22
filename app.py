"""Pension schedule checker and exporter.  Run: streamlit run app.py"""
import io
import re
from datetime import date, datetime
from xml.sax.saxutils import escape

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import Flowable, LongTable, Paragraph, SimpleDocTemplate, Spacer, TableStyle

ID_COLS = re.compile(r"s\.?\s*no|vol|number|\bno\b|a/c|account|ppo|\bid\b|mob|phone|ifsc|aadha|code|regno", re.I)


def fmt(v):
    """Any cell value as display text."""
    if pd.isna(v):
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d-%m-%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


@st.cache_data(show_spinner=False)
def sheet_names(data):
    return pd.ExcelFile(io.BytesIO(data)).sheet_names


@st.cache_data(show_spinner="Reading sheet...")
def read_raw(data, sheet):
    return pd.read_excel(io.BytesIO(data), sheet_name=sheet, header=None, dtype=object)


def detect_header(raw):
    counts = [sum(isinstance(v, str) and bool(v.strip()) for v in row)
              for row in raw.head(20).itertuples(index=False)]
    return counts.index(max(counts)) if counts else 0


@st.cache_data(show_spinner="Cleaning data...")
def clean(raw, header):
    names = [fmt(v) for v in raw.iloc[header]]
    start = header + 1
    # Merge a second header line (e.g. "Total" + "Dues")
    if start < len(raw):
        sub = raw.iloc[start]
        filled = sub.dropna()
        if (pd.isna(sub.iloc[0]) and 0 < len(filled) <= len(names) * 0.6
                and all(isinstance(v, str) for v in filled)):
            names = [f"{n} {fmt(s)}".strip() for n, s in zip(names, sub)]
            start += 1
    seen, unique = {}, []
    for i, name in enumerate(names):
        name = " ".join(name.split()) or f"Column {i + 1}"
        seen[name] = seen.get(name, 0) + 1
        unique.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
    df = raw.iloc[start:].copy()
    df.columns = unique
    df = df.replace(r"^\s*$", None, regex=True).dropna(how="all").dropna(axis=1, how="all")
    # Remove total rows so amounts are not counted twice
    is_total = df.apply(lambda r: any(fmt(v).lower().rstrip(" :") in ("total", "grand total") for v in r), axis=1)
    if len(df):
        df = df[~is_total]
    for col in df.columns:
        values = df[col].dropna()
        if len(values) and all(isinstance(v, (datetime, date)) for v in values):
            df[col] = pd.to_datetime(df[col], errors="coerce")
        elif (len(values) and not ID_COLS.search(col.replace("_", " "))
              and pd.to_numeric(values, errors="coerce").notna().all()):
            df[col] = pd.to_numeric(df[col], errors="coerce")
        else:
            df[col] = df[col].map(fmt)
    return df.reset_index(drop=True)


def make_excel(df, title, left, right):
    wb = Workbook()
    ws = wb.active
    ws.title = "Pension Details"
    n = max(len(df.columns), 4)
    edge = Side(style="thin", color="808080")
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    fill = PatternFill("solid", fgColor="D9E1F2")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    top = Alignment(vertical="top", wrap_text=True)
    bold = Font(bold=True)

    def put(row, col, value, font=None, align=None):
        cell = ws.cell(row, col, value)
        if isinstance(value, str):
            cell.data_type = "s"  # never treat text as a formula
        if font:
            cell.font = font
        if align:
            cell.alignment = align
        return cell

    stamp = f"Generated on: {datetime.now():%d-%m-%Y %H:%M:%S}"
    for row, text, font in ((1, title, Font(bold=True, size=16)), (2, stamp, Font(italic=True))):
        put(row, 1, text, font, center)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n)

    for c, name in enumerate(df.columns, 1):
        cell = put(4, c, name, bold, center)
        cell.fill, cell.border = fill, border
    for r, values in enumerate(df.itertuples(index=False), 5):
        for c, v in enumerate(values, 1):
            cell = put(r, c, None if pd.isna(v) else v, align=top)
            cell.border = border
            if isinstance(v, datetime):
                cell.number_format = "DD-MM-YYYY"
    for c, name in enumerate(df.columns, 1):
        longest = max([len(fmt(v)) for v in df[name]] + [len(name) // 2])
        ws.column_dimensions[get_column_letter(c)].width = min(max(longest + 3, 8), 45)

    first = len(df) + 7  # two blank rows after the table
    span = min(3, n // 2)
    for col, heading, details in ((1, "President", left), (n - span + 1, "Vice President", right)):
        side = "left" if col == 1 else "right"
        for i, text in enumerate(["________________________", heading, *details]):
            put(first + i, col, text, bold if i == 1 else None, Alignment(horizontal=side))
            ws.merge_cells(start_row=first + i, start_column=col, end_row=first + i, end_column=col + span - 1)

    ws.freeze_panes = "A5"
    ws.print_title_rows = "4:4"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


class Signatures(Flowable):
    """Signature block pinned to the bottom of the last page."""

    def __init__(self, left, right):
        super().__init__()
        self.left, self.right = left, right

    def wrap(self, width, height):
        self.width, self.height = width, max(height - 1, 80)
        return self.width, self.height

    def draw(self):
        for x, heading, details, method in (
                (0, "President", self.left, self.canv.drawString),
                (self.width, "Vice President", self.right, self.canv.drawRightString)):
            for i, text in enumerate(["________________________", heading, *details]):
                self.canv.setFont("Helvetica-Bold" if i == 1 else "Helvetica", 9)
                method(x, 52 - i * 12, text)


def make_pdf(df, title, left, right):
    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(A4), leftMargin=18, rightMargin=18,
                            topMargin=22, bottomMargin=24, title=title)
    cols = list(df.columns)
    rows = [[fmt(v) for v in r] for r in df.itertuples(index=False)]
    # Text widths at 1 pt: longest word (minimum) and longest value (preferred)
    low, high = [], []
    for i, name in enumerate(cols):
        texts = {r[i] for r in rows}
        words = [stringWidth(w, "Helvetica", 1) for t in texts for w in t.split()]
        heads = [stringWidth(w, "Helvetica-Bold", 1) for w in name.split()]
        low.append(max(words + heads))
        high.append(max([stringWidth(t, "Helvetica", 1) for t in texts] + [low[-1]]))
    pad = 2
    for size in (9, 8, 7, 6, 5.5, 5, 4.5, 4):
        mins = [w * size + 2 * pad + 0.5 for w in low]
        if sum(mins) <= doc.width - 12:
            break
    usable = doc.width - 12
    if sum(mins) > usable:  # very wide data: shrink evenly, text wraps
        widths = [m * usable / sum(mins) for m in mins]
    else:
        extra = [(h - l) * size for h, l in zip(high, low)]
        share = min(1, (usable - sum(mins)) / (sum(extra) or 1))
        widths = [m + e * share for m, e in zip(mins, extra)]

    body = ParagraphStyle("body", fontName="Helvetica", fontSize=size, leading=size * 1.2)
    head = ParagraphStyle("head", parent=body, fontName="Helvetica-Bold")

    def cell(text, width):
        if stringWidth(text, "Helvetica", size) <= width - 2 * pad:
            return text  # plain strings render much faster
        return Paragraph(escape(text), body)

    data = [[Paragraph(escape(c), head) for c in cols]]
    data += [[cell(t, w) for t, w in zip(r, widths)] for r in rows]
    table = LongTable(data, colWidths=widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E1F2")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
        ("FONT", (0, 1), (-1, -1), "Helvetica", size, size * 1.2),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), pad),
        ("RIGHTPADDING", (0, 0), (-1, -1), pad),
    ]))
    heading = ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=15, leading=19, alignment=1)
    sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=9, alignment=1)

    def page_number(canvas, d):
        canvas.setFont("Helvetica", 7)
        canvas.drawCentredString(d.pagesize[0] / 2, 10, f"Page {d.page}")

    doc.build([Paragraph(escape(title), heading),
               Paragraph(f"Generated on: {datetime.now():%d-%m-%Y %H:%M:%S}", sub),
               Spacer(1, 8), table, Signatures(left, right)],
              onFirstPage=page_number, onLaterPages=page_number)
    return out.getvalue()


def main():
    st.set_page_config(page_title="Pension Schedule Checker", layout="wide")
    st.title("Pension Schedule Checker")

    with st.sidebar:
        st.header("Export settings")
        title = st.text_input("Report Title", "Pension Details - Tittagudi")
        people = []
        for role in ("President", "Vice President"):
            st.subheader(role)
            people.append([
                st.text_input("Name", "Name: ", key=f"{role}n"),
                st.text_input("Designation", role, key=f"{role}d"),
                st.text_input("Phone", "Phone: ", key=f"{role}p"),
            ])

    upload = st.file_uploader("Upload the monthly schedule", type=["xlsx", "xls"])
    if upload is None:
        st.info("Upload an Excel file to begin.")
        return
    try:
        data = upload.getvalue()
        sheets = sheet_names(data)
        default = next((i for i, s in enumerate(sheets)
                        if re.search("SHEDULE|SCHEDULE", s, re.I)), 0)
        sheet = st.selectbox("Sheet", sheets, index=default, key=f"sheet{upload.file_id}")
        raw = read_raw(data, sheet)
        if raw.dropna(how="all").empty:
            st.warning("This sheet is empty.")
            return
        key = f"{upload.file_id}{sheet}"
        header = st.number_input("Header row index (0 = first Excel row)", 0, len(raw) - 1,
                                 detect_header(raw), key=f"h{key}")
        df = clean(raw, int(header))
    except Exception as exc:
        st.error(f"Could not read this file. Check that it is a valid, unprotected Excel file. ({exc})")
        return
    if df.empty:
        st.warning("No data rows below this header row. Try another header row index.")
        return
    key = f"{key}{header}"

    text = df.apply(lambda s: s.map(fmt))
    mask = pd.Series(True, index=df.index)
    query = st.text_input("Search all columns (press Enter)", key=f"q{key}").strip()
    if query:
        mask &= text.apply(lambda s: s.str.contains(query, case=False, regex=False)).any(axis=1)

    numeric = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    categories = [c for c in df.columns
                  if c not in numeric and not ID_COLS.search(c)
                  and not pd.api.types.is_datetime64_any_dtype(df[c])
                  and 1 < text[c].nunique() <= 50]
    with st.expander("Advanced Column Filters"):
        if not categories:
            st.caption("No categorical columns detected.")
        boxes = st.columns(3)
        for i, col in enumerate(categories):
            chosen = boxes[i % 3].multiselect(col, sorted(text[col].unique()), key=f"f{key}{col}",
                                              format_func=lambda v: v or "(blank)")
            if chosen:
                mask &= text[col].isin(chosen)
    view = df[mask]

    st.caption(f"Showing {len(view):,} of {len(df):,} records")
    left_box, right_box = st.columns(2)
    left_box.metric("Total Records", f"{len(view):,}")
    if numeric:
        preferred = next((c for word in ("schedule amount", "net", "amount", "total")
                          for c in numeric if word in c.lower()), numeric[-1])
        amount = right_box.selectbox("Amount column", numeric, numeric.index(preferred), key=f"a{key}")
        right_box.metric(f"Total Amount ({amount})", f"₹ {view[amount].sum():,.0f}")

    st.dataframe(view, width="stretch", hide_index=True, column_config={
        c: st.column_config.DateColumn(c, format="DD-MM-YYYY")
        for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])})

    if view.empty:
        st.warning("No records match the filters, so there is nothing to export.")
        return

    st.subheader("Export filtered records")
    export_cols = st.multiselect("Columns to export (fewer columns give a larger PDF font)",
                                 list(df.columns), list(df.columns), key=f"c{key}")
    if not export_cols:
        st.warning("Select at least one column.")
        return
    out = view[export_cols]
    name = f"Pension_Details_{datetime.now():%d-%m-%Y}"
    a, b = st.columns(2)
    # Files are built only when clicked, so the timestamp is current
    a.download_button("Download Excel", lambda: make_excel(out, title, *people), f"{name}.xlsx",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                      on_click="ignore", width="stretch")
    b.download_button("Download PDF", lambda: make_pdf(out, title, *people), f"{name}.pdf",
                      "application/pdf", on_click="ignore", width="stretch")


if __name__ == "__main__":
    main()
