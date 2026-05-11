"""
Entity-aware Capital Call PPTX generator (Stage 2 + pagination).

Generates a 5-page deck with the portfolio matrix paginated to
MAX_MATRIX_ROWS_PER_PAGE = 5 rows per page. Total slide count is
  4 + N_matrix_pages
where N_matrix_pages depends on the data volume per entity.

Public API:
    generate_capital_call_pptx(data: dict, profile: EntityProfile) -> bytes
"""
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import io
from datetime import datetime

from entity_profiles import EntityProfile
from slide3_builders import (
    build_slide3_page,
    paginate_matrix,
    draw_page_pill,
    MAX_MATRIX_ROWS_PER_PAGE,
)


# ─── Helpers ────────────────────────────────────────────────────────────────

def rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def emu(inches: float) -> int:
    return int(inches * 914400)


WHITE       = rgb("FFFFFF")
DARK_TEXT   = rgb("1A1F35")
GRAY_LABEL  = rgb("8A94A6")
GRAY_BOX    = rgb("EFF2F7")
GRAY_LINE   = rgb("B0B8C8")
GRAY_WARN   = rgb("E8ECF2")
GREEN_AMT   = rgb("1E7E5C")
GREEN_VER   = rgb("0F9B66")


def add_shape(slide, left, top, width, height, fill_color=None):
    shape = slide.shapes.add_shape(1, emu(left), emu(top), emu(width), emu(height))
    shape.line.fill.background()
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    return shape


def add_textbox(slide, left, top, width, height):
    tb = slide.shapes.add_textbox(emu(left), emu(top), emu(width), emu(height))
    tb.line.fill.background()
    return tb


def set_text(shape, text, size, bold=False, color=WHITE, align=PP_ALIGN.LEFT, wrap=True, italic=False):
    tf = shape.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return shape


def add_text(slide, left, top, width, height, text, size, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, wrap=True, italic=False):
    tb = add_textbox(slide, left, top, width, height)
    set_text(tb, text, size, bold, color, align, wrap, italic)
    return tb


def set_slide_bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def add_table(slide, left, top, width, height, rows, cols):
    return slide.shapes.add_table(rows, cols, emu(left), emu(top), emu(width), emu(height)).table


def cell_fill(cell, color):
    cell.fill.solid()
    cell.fill.fore_color.rgb = color


def cell_text(cell, text, size=11, bold=False, color=WHITE, align=PP_ALIGN.LEFT):
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    for r in p.runs:
        p._p.remove(r._r)
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color


def fmt_usd(val) -> str:
    if val in (None, "", "—", "-"):
        return "—"
    s = str(val).replace("$", "").replace(",", "").strip()
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        f = float(s)
        return f"${f:,.2f}"
    except ValueError:
        return str(val)


def _extract_month_year(date_str: str) -> str:
    if not date_str:
        return datetime.now().strftime("%B %Y")
    months = ["January","February","March","April","May","June",
             "July","August","September","October","November","December"]
    for m in months:
        if m in date_str:
            parts = date_str.replace(",", "").split()
            year = next((p for p in parts if p.isdigit() and len(p) == 4), "")
            return f"{m} {year}".strip()
    return date_str


def _short_fund_label(fund_name_long: str, profile: EntityProfile) -> str:
    s = (fund_name_long or "").lower()
    for f in profile.funds:
        if f.short.lower() in s or s in f.short.lower(): return f.short
        for alias in f.aliases:
            if alias.lower() in s: return f.short
    return fund_name_long.split()[0] if fund_name_long else ""


# ═══════════════════════════════════════════════════════════════════════════
# Slide 1: Cover
# ═══════════════════════════════════════════════════════════════════════════

def build_slide1_cover(slide, prs, data, profile: EntityProfile):
    pal = profile.palette
    NAVY_MID = rgb(pal.navy_mid)
    GOLD = rgb(pal.gold)
    GOLD_L = rgb(pal.gold_light)

    set_slide_bg(slide, rgb("121B3D"))

    fund = data.get("fund_name", "")
    notice_date = data.get("notice_date", "")
    due_date = data.get("due_date", "")
    amount_due = data.get("amount_due", "")
    drawdown_no = data.get("drawdown_number", "")
    inv_target = data.get("investment_target", fund)

    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)

    lp_short = profile.display_short.upper()
    tb = add_textbox(slide, 0.45, 0.5, 9.1, 0.4)
    tf = tb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = "APPROVAL FOR MANAGEMENT          "
    r1.font.size, r1.font.bold, r1.font.color.rgb = Pt(11), True, GOLD
    r2 = p.add_run()
    r2.text = lp_short
    r2.font.size, r2.font.bold, r2.font.color.rgb = Pt(11), True, WHITE

    add_text(slide, 0.45, 1.05, 9.1, 1.0, "Capital Call Notice", 44, bold=True, color=WHITE)
    add_text(slide, 0.45, 2.05, 9.1, 0.5, fund, 20, color=GOLD_L)
    add_shape(slide, 0.45, 2.65, 5.0, 0.04, GOLD)

    stats = [
        (0.45, "NOTICE DATE", notice_date),
        (3.55, "DUE DATE", due_date),
        (6.65, "AMOUNT DUE", fmt_usd(amount_due)),
    ]
    for left, label, value in stats:
        add_text(slide, left, 2.90, 2.8, 0.3, label, 9, bold=True, color=GRAY_LABEL)
        add_text(slide, left, 3.20, 2.8, 0.4, value, 16, bold=True, color=WHITE)

    add_shape(slide, 0.45, 3.95, 9.1, 1.0, NAVY_MID)
    add_text(slide, 0.65, 4.05, 8.8, 0.3, "PORTFOLIO INVESTMENT TARGET", 9, bold=True, color=GOLD)
    add_text(slide, 0.65, 4.35, 8.8, 0.4, inv_target, 14, color=WHITE)
    if drawdown_no:
        add_text(slide, 0.65, 4.72, 8.8, 0.28, drawdown_no, 11, color=GOLD_L)

    add_text(slide, 0.45, 5.25, 7.5, 0.2,
             f"{profile.legal_name.upper()}  |  CONFIDENTIAL", 8, color=GRAY_LABEL)


# ═══════════════════════════════════════════════════════════════════════════
# Slide 2: Summary
# ═══════════════════════════════════════════════════════════════════════════

def build_slide2_summary(slide, prs, data, profile: EntityProfile):
    pal = profile.palette
    NAVY_DARK = rgb(pal.navy_dark)
    NAVY_DEEP = rgb(pal.navy_deep)
    NAVY_MID = rgb(pal.navy_mid)
    GOLD = rgb(pal.gold)
    GOLD_L = rgb(pal.gold_light)
    GRAY_ROW = rgb(pal.alt_row)

    set_slide_bg(slide, WHITE)

    fund = data.get("fund_name", "")
    cb = data.get("call_breakdown") or {}
    investments = cb.get("investments", "")
    mgmt_fee = cb.get("management_fee", "")
    eq_interest = cb.get("equalization_interest", "")
    amount_due = data.get("amount_due", "")
    remaining = data.get("undrawn_commitment", "")
    due_date = data.get("due_date", "")
    overpaid = data.get("overpaid_previous", "0")

    show_eq = bool(eq_interest) and profile.accounting.equalization_supported

    add_shape(slide, 0, 0, 0.17, 5.625, GOLD)
    add_shape(slide, 0.35, 0.20, 9.3, 0.65, NAVY_DARK)
    add_text(slide, 0.45, 0.25, 6.0, 0.6, "CAPITAL CALL SUMMARY", 22, bold=True, color=WHITE)
    add_text(slide, 5.5, 0.30, 4.15, 0.4, fund, 11, color=GOLD_L, align=PP_ALIGN.RIGHT)

    rows = []
    rows.append(("Description", profile.display_short.upper(), True, NAVY_DEEP, WHITE, WHITE, True))

    if investments:
        label = "Investments"
        if fund:
            label = f"Investments ({_short_fund_label(fund, profile)})"
        rows.append((label, fmt_usd(investments), False, WHITE, DARK_TEXT, DARK_TEXT, False))
    if mgmt_fee:
        rows.append(("Management Fee", fmt_usd(mgmt_fee), False, GRAY_ROW, DARK_TEXT, DARK_TEXT, False))
    if show_eq:
        rows.append(("Equalization Interest", fmt_usd(eq_interest), False, WHITE, DARK_TEXT, DARK_TEXT, False))

    if investments or mgmt_fee or show_eq:
        rows.append(("Total Capital Call", fmt_usd(amount_due), True, NAVY_MID, WHITE, WHITE, False))

    rows.append(("Under/(Overpaid) previous capital calls",
                 fmt_usd(overpaid) if overpaid not in ("","0") else "$0",
                 False, WHITE, DARK_TEXT, DARK_TEXT, False))

    rows.append((f"TOTAL NET CAPITAL CALL due {due_date}", fmt_usd(amount_due),
                 True, GOLD, WHITE, WHITE, False))

    if remaining:
        rows.append(("Remaining Commitment", fmt_usd(remaining), False, WHITE, DARK_TEXT, GREEN_AMT, False))

    n_rows = len(rows)
    tbl = add_table(slide, 0.35, 1.05, 9.3, 0.42 * n_rows, n_rows, 2)
    tbl.columns[0].width = emu(6.5)
    tbl.columns[1].width = emu(2.8)

    for i, (desc, val, is_bold, fill, c_desc, c_val, is_header) in enumerate(rows):
        tbl.rows[i].height = emu(0.45 if is_bold else 0.38)
        cell_fill(tbl.cell(i, 0), fill)
        cell_fill(tbl.cell(i, 1), fill)
        sz = 13 if is_bold else 12
        cell_text(tbl.cell(i, 0), desc, sz, bold=is_bold, color=c_desc)
        cell_text(tbl.cell(i, 1), val, sz, bold=is_bold, color=c_val, align=PP_ALIGN.RIGHT)

    investor_code = data.get("investor_code", "")
    footer = f"LP Account: {profile.legal_name}"
    if investor_code:
        footer += f"  |  Investor Code: {investor_code}"
    add_text(slide, 0.35, 5.30, 7.5, 0.3, footer, 9, color=GRAY_LABEL)

    if show_eq and data.get("equalization_note"):
        add_text(slide, 0.35, 5.05, 9.3, 0.3,
                 f"* {data['equalization_note']}", 8, color=GRAY_LABEL)


# ═══════════════════════════════════════════════════════════════════════════
# Slide 4: Wire (REDESIGNED — VERIFIED inside gold header bar, no overlap)
# ═══════════════════════════════════════════════════════════════════════════

def build_slide4_wire(slide, prs, data, profile: EntityProfile):
    pal = profile.palette
    NAVY_DARK = rgb(pal.navy_dark)
    NAVY_MID = rgb(pal.navy_mid)
    GOLD = rgb(pal.gold)
    GOLD_L = rgb(pal.gold_light)

    set_slide_bg(slide, WHITE)

    lp = data.get("lp_name") or profile.legal_name
    due_date = data.get("due_date", "")
    amount = data.get("amount_due", "")
    warning = data.get("wire_warning",
                       "Payment must be sent from an account in the exact name of the Limited Partner.")

    src_bank = data.get("source_bank") or profile.source_bank
    src_acct = data.get("source_account") or profile.source_account

    ben_bank = data.get("beneficiary_bank")
    ben_address = data.get("beneficiary_address")
    ben_aba = data.get("beneficiary_aba")
    ben_swift = data.get("beneficiary_swift")
    ben_name = data.get("fund_name")
    ben_acct = data.get("beneficiary_account")
    reference = data.get("reference") or lp

    # ─── Layout: header — body two cards — warning ──────────────────────────
    # Header
    add_shape(slide, 0, 0, 0.17, 5.625, GOLD)
    add_shape(slide, 0.35, 0.20, 9.3, 0.55, NAVY_DARK)
    add_text(slide, 0.45, 0.25, 6.0, 0.5, "WIRE TRANSFER INSTRUCTIONS", 20, bold=True, color=WHITE)
    add_text(slide, 5.5, 0.28, 4.15, 0.4, f"Payment Due: {due_date}", 11, color=GOLD_L, align=PP_ALIGN.RIGHT)

    # ── Body: two cards same height ──
    card_top = 0.95
    card_bottom = 4.75
    card_h = card_bottom - card_top

    src_left = 0.35
    src_right = 4.55
    src_w = src_right - src_left
    ben_left = 4.95
    ben_right = 9.65
    ben_w = ben_right - ben_left

    # ── SOURCE FUND card ──
    add_shape(slide, src_left, card_top, src_w, card_h, rgb("FAFBFD"))
    # navy header bar inside card
    add_shape(slide, src_left, card_top, src_w, 0.42, NAVY_MID)
    add_text(slide, src_left + 0.15, card_top + 0.06, src_w - 0.3, 0.32,
             "SOURCE FUND", 11, bold=True, color=WHITE)

    src_fields = [
        ("Bank Name",      src_bank),
        ("Account Holder", profile.legal_name),
        ("Account No.",    src_acct),
        ("Currency",       "USD"),
        ("Amount",         fmt_usd(amount)),
    ]
    y = card_top + 0.55
    for label, val in src_fields:
        add_text(slide, src_left + 0.2, y, src_w - 0.4, 0.22, label, 9, bold=True, color=GRAY_LABEL)
        is_amount = (label == "Amount")
        c = GOLD if is_amount else DARK_TEXT
        s = 15 if is_amount else 13
        add_text(slide, src_left + 0.2, y + 0.22, src_w - 0.4, 0.34, val, s, bold=True, color=c)
        y += 0.62

    # ── Arrow ──
    arrow_x = (src_right + ben_left) / 2 - 0.18
    arr = add_textbox(slide, arrow_x, 2.60, 0.4, 0.4)
    p = arr.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "▶"; r.font.size, r.font.color.rgb = Pt(22), GOLD

    # ── BENEFICIARY card ──
    add_shape(slide, ben_left, card_top, ben_w, card_h, rgb("FAFBFD"))
    # gold header bar with VERIFIED stamp INSIDE the header (no overlap)
    add_shape(slide, ben_left, card_top, ben_w, 0.42, GOLD)
    add_text(slide, ben_left + 0.15, card_top + 0.06, ben_w * 0.5, 0.32,
             "BENEFICIARY", 11, bold=True, color=WHITE)
    # VERIFIED badge — small pill, inside the gold header, right-aligned
    verified_w = 0.95
    verified_h = 0.26
    verified_x = ben_right - verified_w - 0.15
    verified_y = card_top + 0.08
    add_shape(slide, verified_x, verified_y, verified_w, verified_h, GREEN_VER)
    add_text(slide, verified_x, verified_y + 0.025, verified_w, verified_h - 0.05,
             "✓ VERIFIED", 9, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Beneficiary fields — show "Not provided" italic gray for empty values
    ben_fields = [
        ("Bank Name",    ben_bank),
        ("Bank Address", ben_address),
        ("Account Name", ben_name),
        ("Account No.",  ben_acct),
        ("SWIFT Code",   ben_swift),
        ("Reference",    reference),
    ]
    if ben_aba and str(ben_aba).strip() not in ("", "—", "-"):
        ben_fields.insert(2, ("ABA No.", ben_aba))

    n_fields = len(ben_fields)
    spacing = (card_h - 0.55) / n_fields
    y = card_top + 0.55
    for label, val in ben_fields:
        add_text(slide, ben_left + 0.2, y, ben_w - 0.4, 0.20, label, 8, bold=True, color=GRAY_LABEL)
        if val is None or str(val).strip() in ("", "—", "-"):
            add_text(slide, ben_left + 0.2, y + 0.20, ben_w - 0.4, 0.26,
                     "Not provided", 10, italic=True, color=GRAY_LABEL)
        else:
            add_text(slide, ben_left + 0.2, y + 0.20, ben_w - 0.4, 0.26,
                     str(val), 11, bold=True, color=DARK_TEXT)
        y += spacing

    # ── Warning footer ──
    add_shape(slide, 0.35, 4.95, 7.5, 0.32, GRAY_WARN)
    add_text(slide, 0.45, 4.98, 7.3, 0.25, f"⚠  {warning}", 8, color=DARK_TEXT)


# ═══════════════════════════════════════════════════════════════════════════
# Slide 5: Approval
# ═══════════════════════════════════════════════════════════════════════════

def build_slide5_approval(slide, prs, data, profile: EntityProfile):
    pal = profile.palette
    NAVY_DARK = rgb(pal.navy_dark)
    NAVY_MID = rgb(pal.navy_mid)
    GOLD = rgb(pal.gold)
    GOLD_L = rgb(pal.gold_light)

    set_slide_bg(slide, rgb("121B3D"))

    lp = data.get("lp_name") or profile.legal_name
    fund = data.get("fund_name", "")
    investment = data.get("investment_type",
                          (data.get("call_breakdown") or {}).get("description", "Capital Call"))
    amount_due = data.get("amount_due", "")
    due_date = data.get("due_date", "")
    manager = data.get("fund_manager", "")
    month_year = _extract_month_year(data.get("notice_date", ""))

    payload_sigs = data.get("signatories") or []
    signatories = payload_sigs if payload_sigs else [
        {"role": s.role, "name": s.name} for s in profile.default_signers
    ]

    add_shape(slide, 0, 0, 0.25, 5.625, GOLD)
    add_shape(slide, 0, 5.3, 10.0, 0.325, NAVY_MID)

    add_text(slide, 0.45, 0.4, 9.1, 0.7, "MANAGEMENT APPROVAL", 30, bold=True, color=WHITE)
    add_text(slide, 0.45, 1.1, 9.1, 0.4,
             "Please review and approve the following capital call payment", 14, color=GOLD_L)

    add_shape(slide, 1.5, 1.65, 7.0, 1.8, NAVY_MID)
    add_shape(slide, 1.5, 1.65, 0.07, 1.8, GOLD)

    info_rows = [
        ("Fund:",       fund),
        ("Manager:",    manager) if manager else ("Investment:", investment),
        ("LP Account:", lp),
        ("Amount Due:", f"{fmt_usd(amount_due)}  |  Due: {due_date}"),
    ]
    y = 1.78
    for label, val in info_rows:
        add_text(slide, 1.75, y, 1.5, 0.33, label, 11, bold=True, color=GOLD_L)
        add_text(slide, 3.20, y, 5.1, 0.33, val, 11, color=WHITE)
        y += 0.38

    n_sigs = len(signatories)
    box_w = 9.0 / n_sigs - 0.1
    for i, sig in enumerate(signatories):
        x = 0.25 + i * (box_w + 0.15)
        add_shape(slide, x, 3.45, box_w, 1.64, GRAY_BOX)
        role_tb = add_textbox(slide, x + 0.15, 3.55, box_w - 0.2, 0.30)
        p = role_tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = sig.get("role", "")
        r.font.size, r.font.bold, r.font.color.rgb = Pt(9), True, GOLD
        line_tb = add_textbox(slide, x + 0.15, 4.25, box_w - 0.2, 0.25)
        p = line_tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = "______________________________________"
        r.font.size, r.font.color.rgb = Pt(7), GRAY_LINE
        name_tb = add_textbox(slide, x + 0.15, 4.55, box_w - 0.2, 0.30)
        p = name_tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = sig.get("name", "")
        r.font.size, r.font.bold, r.font.color.rgb = Pt(9), True, DARK_TEXT

    add_text(slide, 0.45, 5.32, 7.5, 0.2,
             f"{profile.legal_name.upper()}  |  {month_year}  |  CONFIDENTIAL", 8, color=GRAY_LABEL)


# ═══════════════════════════════════════════════════════════════════════════
# Main entry — dynamic slide count based on matrix pagination
# ═══════════════════════════════════════════════════════════════════════════

def generate_capital_call_pptx(data: dict, profile: EntityProfile) -> bytes:
    prs = Presentation()
    prs.slide_width = emu(10.0)
    prs.slide_height = emu(5.625)
    blank = prs.slide_layouts[6]

    matrix = data.get("portfolio_matrix") or {}
    matrix_pages = paginate_matrix(matrix, profile.slide3_layout)
    n_matrix_pages = len(matrix_pages)
    total_slides = 4 + n_matrix_pages   # cover + summary + N + wire + approval

    # Slide 1: Cover
    s = prs.slides.add_slide(blank)
    build_slide1_cover(s, prs, data, profile)
    draw_page_pill(s, profile, 1, total_slides)

    # Slide 2: Summary
    s = prs.slides.add_slide(blank)
    build_slide2_summary(s, prs, data, profile)
    draw_page_pill(s, profile, 2, total_slides)

    # Slides 3 .. 2+N: Matrix pages
    for i, page in enumerate(matrix_pages):
        s = prs.slides.add_slide(blank)
        page_info = {
            **page,
            "page_num": i + 1,
            "total_pages": n_matrix_pages,
            "deck_slide_num": 3 + i,
            "deck_total_slides": total_slides,
        }
        # White background for matrix slides
        set_slide_bg(s, WHITE)
        build_slide3_page(s, prs, data, profile, page_info)
        draw_page_pill(s, profile, 3 + i, total_slides)

    # Slide N+3: Wire
    s = prs.slides.add_slide(blank)
    build_slide4_wire(s, prs, data, profile)
    draw_page_pill(s, profile, 3 + n_matrix_pages, total_slides)

    # Slide N+4: Approval
    s = prs.slides.add_slide(blank)
    build_slide5_approval(s, prs, data, profile)
    draw_page_pill(s, profile, 4 + n_matrix_pages, total_slides)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ─── CLI ────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys, json
    from entity_profiles import resolve

    if len(sys.argv) > 1:
        with open(sys.argv[1]) as f:
            data = json.load(f)
    else:
        data = {
            "lp_entity": "LPE",
            "lp_name": "Life Projects Eternals Pte. Ltd.",
            "fund_name": "CA Select Co-Investments 2024 (Cayman Feeder), LP",
            "fund_manager": "Cambridge Associates / State Street",
            "notice_date": "April 03, 2026",
            "due_date": "April 09, 2026",
            "amount_due": "288,742.95",
            "investor_code": "180301",
            "portfolio_matrix": {
                "month_year": "April 2026",
                "due_date_label": "April 09, 2026",
                "current_fund": "CA Select",
                "funds": [
                    {"name":"Clearlake",   "committed":5000000,"total_invested":849744,"remaining":4150256},
                    {"name":"Galvanize",   "committed":1000000,"total_invested":510413,"remaining":489587},
                    {"name":"Thoma Bravo", "committed":5000000,"total_invested":471442,"remaining":4528558},
                    {"name":"CA Select",   "committed":1000000,"total_invested":271081,"remaining":728919},
                ],
                "calls_by_fund": {
                    "Clearlake":   [{"amount":349957,"date":"Sep '25"}, {"amount":499787,"date":"Jan '26"}],
                    "Galvanize":   [{"amount":360165,"date":"Oct '25"}, {"amount":7613,"date":"Oct '25"},
                                    {"amount":124635,"date":"Nov '25"}, {"amount":18000,"date":"Mar '26"}],
                    "Thoma Bravo": [{"amount":471442,"date":"Dec '25"}],
                    "CA Select":   [{"amount":271081,"date":"Apr '26","is_current":True}],
                },
            },
        }

    profile = resolve(data)
    out = generate_capital_call_pptx(data, profile)
    fn = f"test_{profile.code}.pptx"
    with open(fn, "wb") as f:
        f.write(out)
    print(f"Generated {fn}  ({len(out):,} bytes, entity={profile.code})")
