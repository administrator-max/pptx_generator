"""
Capital Call Approval PPTX Generator
Replicates exact style of existing templates (MSA & CA Select).
Input:  JSON dict (from Claude API extraction)
Output: .pptx binary bytes

Usage as library:
    from generate_pptx import generate_capital_call_pptx
    pptx_bytes = generate_capital_call_pptx(data)

Usage as Flask endpoint (see app.py):
    POST /generate  with JSON body
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from lxml import etree
import copy
import io
from datetime import datetime


# ── Color palette (from template analysis) ──────────────────────────────────
GOLD        = RGBColor(0xC9, 0xA8, 0x4C)   # gold accent
GOLD_LIGHT  = RGBColor(0xE8, 0xC9, 0x6A)   # lighter gold
NAVY_DARK   = RGBColor(0x1B, 0x2B, 0x5E)   # header bg
NAVY_MID    = RGBColor(0x2D, 0x3F, 0x7B)   # table total row / info box
NAVY_DEEP   = RGBColor(0x1E, 0x3A, 0x6E)   # portfolio table header
NAVY_BG     = RGBColor(0x0F, 0x1E, 0x4A)   # dark slide bg
DARK_TEXT   = RGBColor(0x1A, 0x1F, 0x35)   # dark body text
GRAY_LABEL  = RGBColor(0x8A, 0x94, 0xA6)   # muted labels
GRAY_ROW    = RGBColor(0xE8, 0xEC, 0xF4)   # alternating table row
GRAY_BOX    = RGBColor(0xEF, 0xF2, 0xF7)   # approval box bg
GRAY_LINE   = RGBColor(0xB0, 0xB8, 0xC8)   # signature line
GRAY_WARN   = RGBColor(0xE8, 0xEC, 0xF2)   # warning bar
GREEN_AMT   = RGBColor(0x1E, 0x7E, 0x5C)   # remaining commitment
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
SLIDE_BG    = RGBColor(0x12, 0x1B, 0x3D)   # slide background


def rgb(hex_str):
    """Helper: '#C9A84C' or 'C9A84C' -> RGBColor"""
    h = hex_str.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def emu(inches):
    return int(inches * 914400)


def add_shape(slide, left, top, width, height, fill_color=None):
    """Add a plain rectangle shape."""
    from pptx.util import Emu as E
    shape = slide.shapes.add_shape(1, emu(left), emu(top), emu(width), emu(height))
    shape.line.fill.background()  # no border
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    return shape


def add_textbox(slide, left, top, width, height):
    from pptx.util import Emu as E
    txBox = slide.shapes.add_textbox(emu(left), emu(top), emu(width), emu(height))
    txBox.line.fill.background()
    return txBox


def set_text(shape, text, size, bold=False, color=WHITE, align=PP_ALIGN.LEFT, wrap=True):
    tf = shape.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return shape


def add_text(slide, left, top, width, height, text, size, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, wrap=True):
    shape = add_textbox(slide, left, top, width, height)
    set_text(shape, text, size, bold, color, align, wrap)
    return shape


def set_slide_bg(slide, color):
    """Set solid background color for entire slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_table(slide, left, top, width, height, rows, cols):
    table_shape = slide.shapes.add_table(rows, cols, emu(left), emu(top), emu(width), emu(height))
    return table_shape.table


def cell_fill(cell, color):
    cell.fill.solid()
    cell.fill.fore_color.rgb = color


def cell_text(cell, text, size=11, bold=False, color=WHITE, align=PP_ALIGN.LEFT):
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    # Clear existing runs
    for r in p.runs:
        p._p.remove(r._r)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


# ── SLIDE BUILDERS ───────────────────────────────────────────────────────────

def build_slide1_cover(slide, prs, data):
    """Cover slide: left gold bar, title, key dates, dark portfolio box, footer."""
    set_slide_bg(slide, SLIDE_BG)

    lp  = data.get("lp_name", "")
    fund = data.get("fund_name", "")
    notice_date = data.get("notice_date", "")
    due_date    = data.get("due_date", "")
    amount_due  = data.get("amount_due", "")
    drawdown_no = data.get("drawdown_number", "")
    inv_target  = data.get("investment_target", fund)

    # Left gold accent bar
    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)

    # Top label: "APPROVAL FOR MANAGEMENT  |  [LP short name]"
    lp_short = lp.upper().replace(" PTE LTD", "").replace(" PTE. LTD", "").strip()
    tb = add_textbox(slide, 0.45, 0.5, 9.1, 0.4)
    tf = tb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "APPROVAL FOR MANAGEMENT          "
    r1.font.size = Pt(11); r1.font.bold = True; r1.font.color.rgb = GOLD
    r2 = p.add_run(); r2.text = lp_short
    r2.font.size = Pt(11); r2.font.bold = True; r2.font.color.rgb = WHITE

    # Main title
    add_text(slide, 0.45, 1.05, 9.1, 1.0, "Capital Call Notice", 44, bold=True, color=WHITE)

    # Fund name
    add_text(slide, 0.45, 2.05, 9.1, 0.5, fund, 20, color=GOLD_LIGHT)

    # Gold divider line
    add_shape(slide, 0.45, 2.65, 5.0, 0.04, GOLD)

    # Three key stats
    stats = [
        (0.45, "NOTICE DATE", notice_date),
        (3.55, "DUE DATE", due_date),
        (6.65, "AMOUNT DUE", f"USD {amount_due}" if not str(amount_due).startswith("USD") else amount_due),
    ]
    for left, label, value in stats:
        add_text(slide, left, 2.90, 2.8, 0.3,  label, 9,  bold=True, color=GRAY_LABEL)
        add_text(slide, left, 3.20, 2.8, 0.4,  value, 16, bold=True, color=WHITE)

    # Dark blue info box at bottom
    add_shape(slide, 0.45, 3.95, 9.1, 1.1, NAVY_MID)
    add_text(slide, 0.65, 4.05, 8.8, 0.3,
             "PORTFOLIO INVESTMENT TARGET", 9, bold=True, color=GOLD)
    add_text(slide, 0.65, 4.35, 8.8, 0.4, inv_target, 14, color=WHITE)
    if drawdown_no:
        add_text(slide, 0.65, 4.72, 8.8, 0.28, drawdown_no, 11, color=GOLD_LIGHT)

    # Footer
    add_text(slide, 0.45, 5.25, 9.1, 0.2,
             f"{lp.upper()}  |  CONFIDENTIAL", 8, color=GRAY_LABEL)


def build_slide2_summary(slide, prs, data):
    """Capital Call Summary with breakdown table."""
    set_slide_bg(slide, SLIDE_BG)

    lp   = data.get("lp_name", "")
    fund = data.get("fund_name", "")
    cb   = data.get("call_breakdown", {})

    investments = cb.get("investments", "")
    mgmt_fee    = cb.get("management_fee", "")
    eq_interest = cb.get("equalization_interest", "")
    amount_due  = data.get("amount_due", "")
    remaining   = data.get("undrawn_commitment", "")
    due_date    = data.get("due_date", "")

    # Header bar
    add_shape(slide, 0, 0, 10.0, 0.9, NAVY_DARK)
    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)
    add_text(slide, 0.45, 0.15, 8.0, 0.6, "CAPITAL CALL SUMMARY", 22, bold=True, color=WHITE)

    # Build table rows dynamically based on available data
    table_rows = []
    # Always add header
    table_rows.append(("Description", fund, True, NAVY_DEEP, WHITE, GOLD_LIGHT))

    if investments:
        table_rows.append(("Investments / expenses", fmt_usd(investments), False, GRAY_ROW, DARK_TEXT, DARK_TEXT))
    if mgmt_fee:
        table_rows.append(("Management Fee", fmt_usd(mgmt_fee), False, WHITE, DARK_TEXT, DARK_TEXT))
    if eq_interest:
        table_rows.append(("Equalization Interest", fmt_usd(eq_interest), False, GRAY_ROW, DARK_TEXT, DARK_TEXT))

    if investments or mgmt_fee or eq_interest:
        table_rows.append(("Total Capital Call", fmt_usd(amount_due), True, NAVY_MID, WHITE, WHITE))

    table_rows.append((f"TOTAL NET CAPITAL CALL due {due_date}", fmt_usd(amount_due), True, GOLD, WHITE, WHITE))

    if remaining:
        table_rows.append(("Remaining Commitment", fmt_usd(remaining), False, WHITE, DARK_TEXT, GREEN_AMT))

    n_rows = len(table_rows)
    tbl = add_table(slide, 0.45, 1.1, 9.1, 0.34 * n_rows, n_rows, 2)

    # Column widths
    tbl.columns[0].width = emu(6.5)
    tbl.columns[1].width = emu(2.6)

    for r_idx, (desc, val, is_bold, fill, c_desc, c_val) in enumerate(table_rows):
        row_h = 0.45 if is_bold else 0.38
        tbl.rows[r_idx].height = emu(row_h)
        cell_fill(tbl.cell(r_idx, 0), fill)
        cell_fill(tbl.cell(r_idx, 1), fill)
        sz = 13 if is_bold else 12
        cell_text(tbl.cell(r_idx, 0), desc, sz, bold=is_bold, color=c_desc)
        cell_text(tbl.cell(r_idx, 1), val,  sz, bold=is_bold, color=c_val, align=PP_ALIGN.RIGHT)

    # Footer note
    footer = f"LP Account: {lp.upper()}"
    if data.get("partner_name"):
        footer += f"  |  Partner: {data['partner_name']}"
    add_text(slide, 0.45, 5.1, 9.1, 0.3, footer, 9, color=GRAY_LABEL)

    # Equalization note if present
    eq_note = data.get("equalization_note", "")
    if eq_note:
        add_text(slide, 0.45, 4.7, 9.1, 0.35, f"* {eq_note}", 8, color=GRAY_LABEL)


def build_slide3_portfolio(slide, prs, data):
    """Portfolio overview — historical capital call table."""
    set_slide_bg(slide, SLIDE_BG)

    lp          = data.get("lp_name", "")
    fund        = data.get("fund_name", "")
    due_date    = data.get("due_date", "")
    amount_due  = data.get("amount_due", "")
    history     = data.get("call_history", [])  # list of {number, amount, date}
    commitment  = data.get("capital_commitment", "")
    drawn       = data.get("drawn_capital", "")
    remaining   = data.get("undrawn_commitment", "")
    month_year  = _extract_month_year(data.get("notice_date", ""))

    # Left accent
    add_shape(slide, 0, 0, 0.17, 5.625, GOLD)

    # Header
    add_text(slide, 0.35, 0.1, 9.3, 0.6, "PORTFOLIO OVERVIEW", 22, bold=True, color=WHITE)
    add_text(slide, 0.35, 0.65, 9.3, 0.4,
             f"{lp.upper().replace(' PTE LTD','').replace(' PTE. LTD','')} Investment Summary — {month_year}",
             13, color=GRAY_LABEL)
    add_text(slide, 0.35, 1.0, 9.3, 0.35,
             f"★ Current Capital Call — Due {due_date}", 11, bold=True, color=GOLD_LIGHT)

    # Summary stats row
    stats = [
        ("Total Committed", fmt_usd(commitment)),
        ("Total Drawn", fmt_usd(drawn)),
        ("Remaining", fmt_usd(remaining)),
        ("Current Call", fmt_usd(amount_due)),
    ]
    stat_w = 2.1
    for idx, (label, val) in enumerate(stats):
        x = 0.35 + idx * (stat_w + 0.1)
        add_shape(slide, x, 1.4, stat_w, 0.75, NAVY_MID)
        add_text(slide, x + 0.1, 1.45, stat_w - 0.2, 0.25, label, 7, bold=True, color=GRAY_LABEL)
        c = GREEN_AMT if label == "Remaining" else (GOLD if label == "Current Call" else WHITE)
        add_text(slide, x + 0.1, 1.68, stat_w - 0.2, 0.4,  val,   12, bold=True, color=c)

    # History table
    if history:
        n_rows = len(history) + 2  # header + rows + total
        n_cols = 3
        tbl = add_table(slide, 0.35, 2.3, 9.3, 0.28 * n_rows, n_rows, n_cols)
        tbl.columns[0].width = emu(1.2)
        tbl.columns[1].width = emu(5.5)
        tbl.columns[2].width = emu(2.6)

        # Header
        tbl.rows[0].height = emu(0.32)
        for c_idx, hdr in enumerate(["Call #", "Description", "Amount"]):
            cell_fill(tbl.cell(0, c_idx), NAVY_DEEP)
            cell_text(tbl.cell(0, c_idx), hdr, 8, bold=True, color=WHITE)

        for r_idx, call in enumerate(history, start=1):
            row_fill = GRAY_ROW if r_idx % 2 == 0 else WHITE
            tbl.rows[r_idx].height = emu(0.28)
            is_current = call.get("is_current", False)
            txt_color  = rgb("B78B32") if is_current else DARK_TEXT
            label = call.get("label", str(r_idx))
            desc  = call.get("description", "Capital Call")
            amt   = call.get("amount", "")
            dt    = call.get("date", "")
            display_label = f"{label} ★" if is_current else label
            cell_fill(tbl.cell(r_idx, 0), row_fill)
            cell_fill(tbl.cell(r_idx, 1), row_fill)
            cell_fill(tbl.cell(r_idx, 2), row_fill)
            cell_text(tbl.cell(r_idx, 0), display_label, 7, color=txt_color)
            cell_text(tbl.cell(r_idx, 1), f"{desc}  {dt}".strip(), 7, color=txt_color)
            cell_text(tbl.cell(r_idx, 2), fmt_usd(amt), 7, color=txt_color, align=PP_ALIGN.RIGHT)

        # Total row
        last = n_rows - 1
        tbl.rows[last].height = emu(0.32)
        cell_fill(tbl.cell(last, 0), rgb("B8942A"))
        cell_fill(tbl.cell(last, 1), rgb("B8942A"))
        cell_fill(tbl.cell(last, 2), rgb("B8942A"))
        cell_text(tbl.cell(last, 0), "Total Drawn", 8, bold=True, color=WHITE)
        cell_text(tbl.cell(last, 1), "", 8, color=WHITE)
        cell_text(tbl.cell(last, 2), fmt_usd(drawn), 8, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    else:
        # No history — show a simple 3-stat box
        add_shape(slide, 0.35, 2.3, 9.3, 2.0, NAVY_MID)
        add_text(slide, 0.55, 2.5, 9.0, 0.35,
                 "Capital commitment and drawdown history not available in source document.",
                 11, color=GRAY_LABEL)

    # Page number
    add_text(slide, 8.5, 0.05, 1.0, 0.35, "Page 3 / 5", 8, color=GRAY_LABEL, align=PP_ALIGN.RIGHT)


def build_slide4_wire(slide, prs, data):
    """Wire Transfer Instructions slide."""
    set_slide_bg(slide, SLIDE_BG)

    lp       = data.get("lp_name", "")
    due_date = data.get("due_date", "")
    amount   = data.get("amount_due", "")
    warning  = data.get("wire_warning",
                        "Payment must be sent from an account in the exact name of the Limited Partner.")

    # Source fund info
    src_bank    = data.get("source_bank", "—")
    src_holder  = lp
    src_acct    = data.get("source_account", "—")
    src_currency= "USD"
    src_amount  = f"USD {amount}" if not str(amount).startswith("USD") else amount

    # Beneficiary info
    ben_bank    = data.get("beneficiary_bank", "—")
    ben_address = data.get("beneficiary_address", "—")
    ben_aba     = data.get("beneficiary_aba", "—")
    ben_swift   = data.get("beneficiary_swift", "—")
    ben_name    = data.get("fund_name", "—")
    ben_acct    = data.get("beneficiary_account", "—")
    reference   = data.get("reference", lp)

    # Header bar
    add_shape(slide, 0, 0, 10.0, 0.9, NAVY_DARK)
    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)
    add_text(slide, 0.45, 0.15, 8.0, 0.6, "WIRE TRANSFER INSTRUCTIONS", 22, bold=True, color=WHITE)
    add_text(slide, 0.45, 0.15, 9.5, 0.6, f"Payment Due: {due_date}", 13, color=GOLD_LIGHT, align=PP_ALIGN.RIGHT)

    # ── SOURCE FUND panel (left) ──────────────────────────────────────────────
    add_shape(slide, 0.35, 1.05, 4.3, 4.0, WHITE)
    add_shape(slide, 0.35, 1.05, 4.3, 0.42, NAVY_MID)
    add_text(slide, 0.45, 1.11, 4.1, 0.3, "SOURCE FUND", 11, bold=True, color=WHITE)

    src_fields = [
        ("Bank Name",      src_bank),
        ("Account Holder", src_holder),
        ("Account No.",    src_acct),
        ("Currency",       src_currency),
        ("Amount",         src_amount),
    ]
    y = 1.60
    for label, val in src_fields:
        add_text(slide, 0.55, y,      3.9, 0.22, label, 9,  bold=True, color=GRAY_LABEL)
        c = GOLD if label == "Amount" else DARK_TEXT
        s = 15 if label == "Amount" else 13
        add_text(slide, 0.55, y+0.22, 3.9, 0.34, val,   s,  bold=True, color=c)
        y += 0.62

    # Arrow connector between panels
    add_shape(slide, 4.62, 2.65, 0.4, 0.04, GOLD)
    arrow_tb = add_textbox(slide, 4.58, 2.50, 0.5, 0.30)
    p = arrow_tb.text_frame.paragraphs[0]
    r = p.add_run(); r.text = "▶"; r.font.size = Pt(16); r.font.color.rgb = GOLD

    # ── BENEFICIARY panel (right) ─────────────────────────────────────────────
    add_shape(slide, 5.0, 1.05, 4.65, 4.0, WHITE)
    add_shape(slide, 5.0, 1.05, 4.65, 0.42, GOLD)
    add_text(slide, 5.1, 1.11, 4.45, 0.3, "BENEFICIARY", 11, bold=True, color=WHITE)

    # Skip ABA if empty, to save space
    ben_fields = [
        ("Bank Name",     ben_bank),
        ("Bank Address",  ben_address),
    ]
    if ben_aba and ben_aba not in ("—", "-", ""):
        ben_fields.append(("ABA No.", ben_aba))
    ben_fields += [
        ("Account Name",  ben_name),
        ("Account No.",   ben_acct),
        ("SWIFT Code",    ben_swift),
        ("Reference",     reference),
    ]
    y = 1.58
    for label, val in ben_fields:
        add_text(slide, 5.1, y,      4.35, 0.20, label, 8, bold=True, color=GRAY_LABEL)
        add_text(slide, 5.1, y+0.20, 4.35, 0.27, val,   11, bold=True, color=DARK_TEXT)
        y += 0.50

    # Verified badge — positioned bottom-right inside beneficiary panel (not clipped)
    add_shape(slide, 7.4, 4.85, 1.3, 0.40, rgb("CC1111"))
    add_text(slide, 7.4, 4.87, 1.3, 0.36, "VERIFIED", 11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Warning bar at bottom
    add_shape(slide, 0.35, 5.15, 9.3, 0.32, GRAY_WARN)
    add_text(slide, 0.45, 5.18, 9.1, 0.25,
             f"⚠  {warning}", 8, color=DARK_TEXT)


def build_slide5_approval(slide, prs, data):
    """Management Approval slide with signature boxes."""
    set_slide_bg(slide, SLIDE_BG)

    lp          = data.get("lp_name", "")
    fund        = data.get("fund_name", "")
    investment  = data.get("investment_type", data.get("call_breakdown", {}).get("description", "Capital Call"))
    amount_due  = data.get("amount_due", "")
    due_date    = data.get("due_date", "")
    manager     = data.get("fund_manager", "")
    month_year  = _extract_month_year(data.get("notice_date", ""))

    signatories = data.get("signatories", [
        {"role": "Prepared by",     "name": ""},
        {"role": "Approved by",     "name": ""},
        {"role": "Acknowledged by", "name": ""},
    ])

    # Gold left bar
    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)
    # Blue bottom bar
    add_shape(slide, 0, 5.3, 10.0, 0.325, NAVY_MID)

    # Title
    add_text(slide, 0.45, 0.4, 9.1, 0.7, "MANAGEMENT APPROVAL", 30, bold=True, color=WHITE)
    add_text(slide, 0.45, 1.1, 9.1, 0.4,
             "Please review and approve the following capital call payment", 14, color=GOLD_LIGHT)

    # Info box
    add_shape(slide, 1.5, 1.65, 7.0, 1.8, NAVY_MID)
    add_shape(slide, 1.5, 1.65, 0.07, 1.8, GOLD)  # gold left accent on box

    info_rows = [
        ("Fund:",       fund),
        ("Manager:",    manager) if manager else ("Investment:", investment),
        ("LP Account:", lp),
        ("Amount Due:", f"USD {amount_due}  |  Due: {due_date}" if not str(amount_due).startswith("USD")
                        else f"{amount_due}  |  Due: {due_date}"),
    ]
    y = 1.78
    for label, val in info_rows:
        add_text(slide, 1.75, y, 1.5,  0.33, label, 11, bold=True, color=GOLD_LIGHT)
        add_text(slide, 3.20, y, 5.1,  0.33, val,   11, color=WHITE)
        y += 0.38

    # Signature boxes
    n_sigs = len(signatories)
    box_w  = 9.0 / n_sigs - 0.1
    for idx, sig in enumerate(signatories):
        x = 0.25 + idx * (box_w + 0.15)
        bx = add_shape(slide, x, 3.45, box_w, 1.64, GRAY_BOX)

        # Role label
        role_tb = add_textbox(slide, x + 0.15, 3.55, box_w - 0.2, 0.30)
        p = role_tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = sig.get("role", ""); r.font.size = Pt(9)
        r.font.bold = True; r.font.color.rgb = GOLD

        # Signature line
        line_tb = add_textbox(slide, x + 0.15, 4.25, box_w - 0.2, 0.25)
        p = line_tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = "______________________________________"
        r.font.size = Pt(7); r.font.color.rgb = GRAY_LINE

        # Name
        name_tb = add_textbox(slide, x + 0.15, 4.55, box_w - 0.2, 0.30)
        p = name_tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = sig.get("name", ""); r.font.size = Pt(9)
        r.font.bold = True; r.font.color.rgb = DARK_TEXT

    # Footer
    add_text(slide, 0.45, 5.32, 9.1, 0.2,
             f"{lp.upper()}  |  {month_year}  |  CONFIDENTIAL", 8, color=GRAY_LABEL)


# ── HELPERS ───────────────────────────────────────────────────────────────────

def fmt_usd(val):
    """Format a value as USD string. Accepts number or string like '288742.95' or '$288,742.95'."""
    if not val or val in ("—", "-", ""):
        return "—"
    s = str(val).replace("$", "").replace(",", "").strip()
    try:
        f = float(s)
        return f"${f:,.2f}"
    except:
        return str(val)


def _extract_month_year(date_str):
    """'April 1, 2026' -> 'April 2026'"""
    if not date_str:
        return datetime.now().strftime("%B %Y")
    months = ["January","February","March","April","May","June",
              "July","August","September","October","November","December"]
    for m in months:
        if m in date_str:
            # extract year
            parts = date_str.replace(",", "").split()
            year = next((p for p in parts if p.isdigit() and len(p) == 4), "")
            return f"{m} {year}"
    return date_str


# ── MAIN ENTRY POINT ──────────────────────────────────────────────────────────

def generate_capital_call_pptx(data: dict) -> bytes:
    """
    Generate a 5-slide Capital Call Approval PPTX.

    Args:
        data: Extracted fields dict (from Claude JSON output)

    Returns:
        bytes: The .pptx file as binary bytes (ready to write or send via HTTP)
    """
    prs = Presentation()
    prs.slide_width  = emu(10.0)
    prs.slide_height = emu(5.625)

    blank_layout = prs.slide_layouts[6]  # blank layout

    slides_builders = [
        build_slide1_cover,
        build_slide2_summary,
        build_slide3_portfolio,
        build_slide4_wire,
        build_slide5_approval,
    ]

    for builder in slides_builders:
        slide = prs.slides.add_slide(blank_layout)
        builder(slide, prs, data)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ── CLI TEST ──────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys, json

    if len(sys.argv) > 1:
        with open(sys.argv[1]) as f:
            data = json.load(f)
    else:
        # Sample test data (MSA-style)
        data = {
            "fund_name": "MSA Venture Fund III L.P.",
            "lp_name": "Five Elements Capital Pte Ltd",
            "notice_date": "April 1, 2026",
            "due_date": "April 17, 2026",
            "amount_due": "4,986.30",
            "capital_commitment": "1,000,000.00",
            "drawn_capital": "904,715.24",
            "undrawn_commitment": "95,284.76",
            "drawdown_number": "Drawdown Notice #18",
            "investment_target": "MSA Venture Fund III L.P. — Management Fee",
            "investment_type": "Management Fee",
            "fund_manager": "",
            "call_breakdown": {
                "investments": "",
                "management_fee": "4,986.30",
                "equalization_interest": "",
                "description": "Management Fee"
            },
            "source_bank": "Barclays",
            "source_account": "72594433",
            "beneficiary_bank": "East-West Bank",
            "beneficiary_address": "9300 Flair Drive, 4th Fl. El Monte, CA 91731",
            "beneficiary_aba": "—",
            "beneficiary_swift": "EWBKUS66XXX",
            "beneficiary_account": "8003211862",
            "reference": "Five Elements Capital Pte Ltd",
            "wire_warning": "Payment must be sent from an account in the exact name of the Limited Partner. After wiring, provide SWIFT/federal reference to MSAVFIII@langhamhall.com",
            "signatories": [
                {"role": "Prepared by",     "name": "Yopi Ivanda"},
                {"role": "Approved by",     "name": "Kimin Tanoto"},
                {"role": "Acknowledged by", "name": "Fiona Tanoto"}
            ],
            "call_history": []
        }

    out_path = "test_output.pptx"
    pptx_bytes = generate_capital_call_pptx(data)
    with open(out_path, "wb") as f:
        f.write(pptx_bytes)
    print(f"Generated: {out_path}  ({len(pptx_bytes):,} bytes)")
