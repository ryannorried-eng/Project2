"""Generate a DCF (Discounted Cash Flow) model as an Excel file."""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter


def create_dcf_model(filename: str = "dcf_model.xlsx") -> None:
    wb = openpyxl.Workbook()

    # ── Styles ──────────────────────────────────────────────
    header_font = Font(bold=True, size=12, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    section_font = Font(bold=True, size=11, color="2F5496")
    input_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # light yellow
    output_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")  # light blue
    result_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # light green
    bold = Font(bold=True)
    thin_border = Border(
        bottom=Side(style="thin", color="999999"),
    )
    num_fmt = '#,##0'
    pct_fmt = '0.0%'
    dollar_fmt = '$#,##0'
    dollar_fmt2 = '$#,##0.00'

    def style_header_row(ws, row, max_col):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=row, column=c)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

    def style_input_cell(cell):
        cell.fill = input_fill
        cell.font = Font(color="000000")

    # ================================================================
    # SHEET 1: Assumptions
    # ================================================================
    ws_a = wb.active
    ws_a.title = "Assumptions"
    ws_a.sheet_properties.tabColor = "2F5496"
    ws_a.column_dimensions["A"].width = 35
    ws_a.column_dimensions["B"].width = 18

    r = 1
    ws_a.cell(r, 1, "DCF MODEL — KEY ASSUMPTIONS").font = Font(bold=True, size=14, color="2F5496")
    r = 2
    ws_a.cell(r, 1, "Yellow cells are editable inputs").font = Font(italic=True, color="808080")

    # — Company basics
    r = 4
    ws_a.cell(r, 1, "COMPANY BASICS").font = section_font
    labels_basics = [
        ("Company Name", "Sample Corp", None),
        ("Current Share Price ($)", 50.00, dollar_fmt2),
        ("Shares Outstanding (M)", 100, num_fmt),
        ("Net Debt ($M)", 500, num_fmt),
    ]
    for i, (label, val, fmt) in enumerate(labels_basics):
        ws_a.cell(r + 1 + i, 1, label)
        c = ws_a.cell(r + 1 + i, 2, val)
        if fmt:
            c.number_format = fmt
        style_input_cell(c)

    # — Revenue assumptions
    r = 10
    ws_a.cell(r, 1, "REVENUE & GROWTH").font = section_font
    labels_rev = [
        ("Base Year Revenue ($M)", 1000, num_fmt),
        ("Year 1 Revenue Growth", 0.10, pct_fmt),
        ("Year 2 Revenue Growth", 0.08, pct_fmt),
        ("Year 3 Revenue Growth", 0.07, pct_fmt),
        ("Year 4 Revenue Growth", 0.06, pct_fmt),
        ("Year 5 Revenue Growth", 0.05, pct_fmt),
    ]
    for i, (label, val, fmt) in enumerate(labels_rev):
        ws_a.cell(r + 1 + i, 1, label)
        c = ws_a.cell(r + 1 + i, 2, val)
        c.number_format = fmt
        style_input_cell(c)

    # — Margins & costs
    r = 18
    ws_a.cell(r, 1, "MARGINS & COSTS").font = section_font
    labels_margins = [
        ("EBITDA Margin", 0.25, pct_fmt),
        ("Depreciation & Amortization (% Rev)", 0.03, pct_fmt),
        ("Tax Rate", 0.25, pct_fmt),
        ("Capital Expenditures (% Rev)", 0.05, pct_fmt),
        ("Change in NWC (% Rev)", 0.01, pct_fmt),
    ]
    for i, (label, val, fmt) in enumerate(labels_margins):
        ws_a.cell(r + 1 + i, 1, label)
        c = ws_a.cell(r + 1 + i, 2, val)
        c.number_format = fmt
        style_input_cell(c)

    # — Discount rate & terminal value
    r = 25
    ws_a.cell(r, 1, "VALUATION").font = section_font
    labels_val = [
        ("WACC (Discount Rate)", 0.10, pct_fmt),
        ("Terminal Growth Rate", 0.025, pct_fmt),
    ]
    for i, (label, val, fmt) in enumerate(labels_val):
        ws_a.cell(r + 1 + i, 1, label)
        c = ws_a.cell(r + 1 + i, 2, val)
        c.number_format = fmt
        style_input_cell(c)

    # ================================================================
    # SHEET 2: DCF Model
    # ================================================================
    ws = wb.create_sheet("DCF Model")
    ws.sheet_properties.tabColor = "2F5496"
    ws.column_dimensions["A"].width = 35
    for col in range(2, 8):
        ws.column_dimensions[get_column_letter(col)].width = 16

    # Shorthand to reference Assumptions cells
    A = "Assumptions"

    # Header row
    r = 1
    headers = ["", "Base Year", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]
    for c, h in enumerate(headers, 1):
        ws.cell(r, c, h)
    style_header_row(ws, r, 7)

    # ── Revenue ─────────────────────────────────────────────
    r = 3
    ws.cell(r, 1, "REVENUE").font = section_font

    r = 4
    ws.cell(r, 1, "Revenue Growth")
    ws.cell(r, 2, "—").alignment = Alignment(horizontal="center")
    # Growth rates from assumptions: B12..B16
    for i in range(5):
        c = ws.cell(r, 3 + i)
        c.value = f"={A}!B{12 + i}"
        c.number_format = pct_fmt

    r = 5
    ws.cell(r, 1, "Revenue ($M)").font = bold
    # Base year revenue
    ws.cell(r, 2, f"={A}!B11").number_format = num_fmt
    # Projected: prior year * (1 + growth)
    for i in range(5):
        col = 3 + i
        prev_col = get_column_letter(col - 1)
        c = ws.cell(r, col)
        c.value = f"={prev_col}5*(1+{get_column_letter(col)}4)"
        c.number_format = num_fmt
        c.font = bold

    # ── EBITDA ──────────────────────────────────────────────
    r = 7
    ws.cell(r, 1, "EBITDA & OPERATING INCOME").font = section_font

    r = 8
    ws.cell(r, 1, "EBITDA Margin")
    for col in range(2, 8):
        c = ws.cell(r, col, f"={A}!B19")
        c.number_format = pct_fmt

    r = 9
    ws.cell(r, 1, "EBITDA ($M)").font = bold
    for col in range(2, 8):
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"={cl}5*{cl}8")
        c.number_format = num_fmt
        c.font = bold

    r = 10
    ws.cell(r, 1, "D&A (% Revenue)")
    for col in range(2, 8):
        ws.cell(r, col, f"={A}!B20").number_format = pct_fmt

    r = 11
    ws.cell(r, 1, "D&A ($M)")
    for col in range(2, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}5*{cl}10").number_format = num_fmt

    r = 12
    ws.cell(r, 1, "EBIT ($M)").font = bold
    for col in range(2, 8):
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"={cl}9-{cl}11")
        c.number_format = num_fmt
        c.font = bold

    # ── Free Cash Flow ──────────────────────────────────────
    r = 14
    ws.cell(r, 1, "FREE CASH FLOW").font = section_font

    r = 15
    ws.cell(r, 1, "EBIT ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}12").number_format = num_fmt

    r = 16
    ws.cell(r, 1, "Tax Rate")
    for col in range(3, 8):
        ws.cell(r, col, f"={A}!B21").number_format = pct_fmt

    r = 17
    ws.cell(r, 1, "Taxes ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}15*{cl}16").number_format = num_fmt

    r = 18
    ws.cell(r, 1, "NOPAT ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}15-{cl}17").number_format = num_fmt

    r = 19
    ws.cell(r, 1, "Add: D&A ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}11").number_format = num_fmt

    r = 20
    ws.cell(r, 1, "Less: CapEx (% Rev)")
    for col in range(3, 8):
        ws.cell(r, col, f"={A}!B22").number_format = pct_fmt

    r = 21
    ws.cell(r, 1, "CapEx ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}5*{cl}20").number_format = num_fmt

    r = 22
    ws.cell(r, 1, "Less: Change in NWC (% Rev)")
    for col in range(3, 8):
        ws.cell(r, col, f"={A}!B23").number_format = pct_fmt

    r = 23
    ws.cell(r, 1, "Change in NWC ($M)")
    for col in range(3, 8):
        cl = get_column_letter(col)
        ws.cell(r, col, f"={cl}5*{cl}22").number_format = num_fmt

    r = 25
    ws.cell(r, 1, "Unlevered Free Cash Flow ($M)").font = bold
    for col in range(3, 8):
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"={cl}18+{cl}19-{cl}21-{cl}23")
        c.number_format = num_fmt
        c.font = bold
        c.fill = output_fill

    # ── Terminal Value & DCF ────────────────────────────────
    r = 27
    ws.cell(r, 1, "VALUATION").font = section_font

    r = 28
    ws.cell(r, 1, "WACC")
    ws.cell(r, 2, f"={A}!B26").number_format = pct_fmt

    r = 29
    ws.cell(r, 1, "Terminal Growth Rate")
    ws.cell(r, 2, f"={A}!B27").number_format = pct_fmt

    # Discount factors
    r = 31
    ws.cell(r, 1, "Discount Factor")
    for i in range(5):
        col = 3 + i
        c = ws.cell(r, col, f"=1/(1+B28)^{i + 1}")
        c.number_format = '0.0000'

    # PV of FCFs
    r = 32
    ws.cell(r, 1, "PV of FCF ($M)")
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        c = ws.cell(r, col, f"={cl}25*{cl}31")
        c.number_format = num_fmt
        c.fill = output_fill

    # Terminal value
    r = 34
    ws.cell(r, 1, "Terminal Value (Gordon Growth)").font = bold
    # TV = FCF_5 * (1 + g) / (WACC - g)
    ws.cell(r, 2, "=G25*(1+B29)/(B28-B29)").number_format = num_fmt

    r = 35
    ws.cell(r, 1, "PV of Terminal Value ($M)").font = bold
    ws.cell(r, 2, "=B34*G31").number_format = num_fmt

    # Sum of PV of FCFs
    r = 37
    ws.cell(r, 1, "Sum of PV of FCFs ($M)").font = bold
    ws.cell(r, 2, "=SUM(C32:G32)").number_format = num_fmt

    # Enterprise value
    r = 38
    ws.cell(r, 1, "Enterprise Value ($M)").font = Font(bold=True, size=12)
    c = ws.cell(r, 2, "=B37+B35")
    c.number_format = num_fmt
    c.font = Font(bold=True, size=12)
    c.fill = result_fill

    # Equity value
    r = 40
    ws.cell(r, 1, "Less: Net Debt ($M)")
    ws.cell(r, 2, f"={A}!B8").number_format = num_fmt

    r = 41
    ws.cell(r, 1, "Equity Value ($M)").font = Font(bold=True, size=12)
    c = ws.cell(r, 2, "=B38-B40")
    c.number_format = num_fmt
    c.font = Font(bold=True, size=12)
    c.fill = result_fill

    r = 42
    ws.cell(r, 1, "Shares Outstanding (M)")
    ws.cell(r, 2, f"={A}!B7").number_format = num_fmt

    r = 44
    ws.cell(r, 1, "Implied Share Price").font = Font(bold=True, size=14, color="2F5496")
    c = ws.cell(r, 2, "=B41/B42")
    c.number_format = dollar_fmt2
    c.font = Font(bold=True, size=14, color="2F5496")
    c.fill = result_fill

    r = 45
    ws.cell(r, 1, "Current Share Price")
    ws.cell(r, 2, f"={A}!B6").number_format = dollar_fmt2

    r = 46
    ws.cell(r, 1, "Upside / Downside").font = bold
    c = ws.cell(r, 2, "=B44/B45-1")
    c.number_format = pct_fmt
    c.font = Font(bold=True, size=12)
    c.fill = result_fill

    # ── Save ────────────────────────────────────────────────
    wb.save(filename)
    print(f"DCF model saved to {filename}")


if __name__ == "__main__":
    create_dcf_model()
