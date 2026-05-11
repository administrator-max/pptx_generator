"""
slide3_builders.py — paginated portfolio matrix renderers (Stage 2 + pagination).

Pagination: MAX_MATRIX_ROWS_PER_PAGE = 5. Each page renders 1 header row +
up to 5 body rows. Summary rows (Total Invested / Total Committed /
Remaining for 5E and LPE; TOTAL row for ATH) appear ONLY on the last page.

Layouts:
    5E   → calls_as_rows                  rows = calls   → paginate by calls
    ATH  → funds_as_rows                  rows = funds   → paginate by funds
    LPE  → calls_as_rows_with_total       rows = calls   → paginate by calls
"""
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

from entity_profiles import EntityProfile, Fund


# ═══════════════════════════════════════════════════════════════════════════
# Constants
# ═══════════════════════════════════════════════════════════════════════════

MAX_MATRIX_ROWS_PER_PAGE = 5


# ─── Local helpers ─────────────────────────────────────────────────────────

def _rgb(h: str) -> RGBColor:
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _emu(inches: float) -> int:
    return int(inches * 914400)


WHITE        = _rgb("FFFFFF")
DARK_TEXT    = _rgb("1A1F35")
DARK_GOLD    = _rgb("8E6F1A")
GRAY_LABEL   = _rgb("8A94A6")
GREEN_AMT    = _rgb("1E7E5C")
EMDASH       = "—"


def _shape(slide, left, top, width, height, fill=None):
    s = slide.shapes.add_shape(1, _emu(left), _emu(top), _emu(width), _emu(height))
    s.line.fill.background()
    if fill is not None:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    return s


def _textbox(slide, left, top, width, height):
    tb = slide.shapes.add_textbox(_emu(left), _emu(top), _emu(width), _emu(height))
    tb.line.fill.background()
    return tb


def _set_text(shape, text, size, bold=False, color=WHITE, align=PP_ALIGN.LEFT, italic=False):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = _emu(0.04)
    tf.margin_top = tf.margin_bottom = _emu(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return shape


def _add_text(slide, left, top, w, h, text, size, bold=False, color=WHITE, align=PP_ALIGN.LEFT, italic=False):
    tb = _textbox(slide, left, top, w, h)
    _set_text(tb, text, size, bold, color, align, italic)
    return tb


def _add_table(slide, left, top, w, h, rows, cols):
    return slide.shapes.add_table(rows, cols, _emu(left), _emu(top), _emu(w), _emu(h)).table


def _cell_fill(cell, color):
    cell.fill.solid()
    cell.fill.fore_color.rgb = color


def _cell_set(cell, line1, size=10, bold=False, color=DARK_TEXT, align=PP_ALIGN.CENTER,
              line2=None, line2_color=None, italic=False):
    tf = cell.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = _emu(0.04)
    tf.margin_top = tf.margin_bottom = _emu(0.02)
    for p in list(tf.paragraphs):
        for r in list(p.runs):
            p._p.remove(r._r)
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    p.line_spacing = 1.0
    r = p.add_run()
    r.text = line1
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    if line2:
        p2 = tf.add_paragraph()
        p2.alignment = align
        p2.space_before = Pt(0)
        p2.space_after = Pt(0)
        p2.line_spacing = 1.0
        r2 = p2.add_run()
        r2.text = line2
        r2.font.size = Pt(max(size - 1, 6))
        r2.font.color.rgb = (line2_color or color)


def _short_date(s: str) -> str:
    if not s: return ""
    s = s.replace("'", "’")
    parts = s.replace(",", "").split()
    if len(parts) == 2 and parts[1].isdigit() and len(parts[1]) == 4:
        return f"{parts[0]} ’{parts[1][2:]}"
    return s


def _fmt_int(v) -> str:
    if v in (None, "", "—"): return EMDASH
    try: n = float(str(v).replace("$","").replace(",","").replace("(","-").replace(")",""))
    except (TypeError, ValueError): return EMDASH
    return f"${n:,.0f}"


def _to_float_safe(v) -> float:
    try: return float(str(v).replace("$","").replace(",","").replace("(","-").replace(")",""))
    except (TypeError, ValueError, AttributeError): return 0.0


def _fmt_call_amount(cell: dict, profile: EntityProfile) -> str:
    amt = cell.get("amount")
    if amt in (None, "", "—"): return EMDASH
    try: n = float(str(amt).replace("$","").replace(",","").replace("(","-").replace(")",""))
    except (TypeError, ValueError): return EMDASH
    is_dist = bool(cell.get("is_distribution")) or n < 0
    val = abs(n)
    if is_dist:
        if profile.accounting.distribution_sign == "parentheses":
            return f"(${val:,.0f})"
        return f"-${val:,.0f}"
    return f"${val:,.0f}"


# ═══════════════════════════════════════════════════════════════════════════
# Pagination
# ═══════════════════════════════════════════════════════════════════════════

def paginate_matrix(matrix: dict, layout: str) -> list:
    """Return a list of page dicts: {start_row, end_row, is_last_page}.

    For calls layouts: rows are call indices (across all funds).
    For funds layouts: rows are funds.
    """
    if not matrix:
        return [{"start_row": 0, "end_row": 0, "is_last_page": True}]

    if layout in ("calls_as_rows", "calls_as_rows_with_total"):
        cbf = matrix.get("calls_by_fund") or {}
        total = max((len(v) for v in cbf.values()), default=0)
    elif layout == "funds_as_rows":
        total = len(matrix.get("funds") or [])
    else:
        total = 0

    if total == 0:
        return [{"start_row": 0, "end_row": 0, "is_last_page": True}]

    pages = []
    for start in range(0, total, MAX_MATRIX_ROWS_PER_PAGE):
        end = min(start + MAX_MATRIX_ROWS_PER_PAGE, total)
        pages.append({
            "start_row": start,
            "end_row": end,
            "is_last_page": end >= total,
        })
    return pages


# ─── Common header / footer / page-pill ────────────────────────────────────

def _draw_header(slide, profile: EntityProfile, matrix: dict, page_info: dict = None):
    pal = profile.palette
    NAVY = _rgb(pal.navy_dark)
    GOLD = _rgb(pal.gold)
    GOLD_L = _rgb(pal.gold_light)
    _shape(slide, 0, 0, 0.17, 5.625, GOLD)
    _shape(slide, 0.35, 0.20, 9.3, 0.55, NAVY)
    _add_text(slide, 0.45, 0.25, 5.5, 0.48, "PORTFOLIO OVERVIEW", 20, bold=True, color=WHITE)
    subtitle = f"{profile.display_short} Investment Summary — {matrix.get('month_year','')}"
    _add_text(slide, 5.5, 0.30, 4.15, 0.4, subtitle, 12, color=GOLD_L, align=PP_ALIGN.RIGHT)

    # Optional inline page indicator under header — only when paginated
    if page_info and page_info.get("total_pages", 1) > 1:
        rng = f"Capital Calls {page_info['start_row']+1}–{page_info['end_row']}" \
              if profile.slide3_layout != "funds_as_rows" \
              else f"Funds {page_info['start_row']+1}–{page_info['end_row']}"
        _add_text(slide, 0.45, 0.78, 6.0, 0.18, rng, 8, italic=True, color=GRAY_LABEL)


def _draw_footer(slide, profile: EntityProfile, matrix: dict, page_info: dict = None):
    pal = profile.palette
    GOLD = _rgb(pal.gold)
    due = matrix.get("due_date_label", "")
    if due and (not page_info or page_info.get("is_last_page", True)):
        # Show "★ Current Capital Call — Due X" only on last matrix page
        _add_text(slide, 0.45, 5.38, 6.0, 0.22,
                  f"★ Current Capital Call — Due {due}", 9, italic=True, color=GOLD, align=PP_ALIGN.LEFT)


def draw_page_pill(slide, profile: EntityProfile, slide_num: int, total_slides: int):
    """Gold pill at bottom-right with current deck page indicator. On every slide."""
    pal = profile.palette
    GOLD_L = _rgb(pal.gold_light)
    NAVY = _rgb(pal.navy_dark)
    _shape(slide, 8.40, 5.32, 1.25, 0.26, GOLD_L)
    _add_text(slide, 8.40, 5.34, 1.25, 0.22,
              f"Page {slide_num} / {total_slides}", 9, bold=True, color=NAVY, align=PP_ALIGN.CENTER)


# ─── Common helpers ────────────────────────────────────────────────────────

def _is_current_fund(fund_name: str, matrix: dict) -> bool:
    return (matrix.get("current_fund") or "").strip().lower() == fund_name.strip().lower()


def _cell_for(fund_name: str, idx: int, matrix: dict) -> dict:
    cbf = matrix.get("calls_by_fund") or {}
    arr = cbf.get(fund_name) or []
    return arr[idx] if idx < len(arr) else {}


# ═══════════════════════════════════════════════════════════════════════════
# 5E layout: calls_as_rows (paginated)
# ═══════════════════════════════════════════════════════════════════════════

def build_slide3_5E(slide, prs, data, profile: EntityProfile, matrix: dict, page_info: dict):
    pal = profile.palette
    NAVY_DEEP = _rgb(pal.navy_deep)
    NAVY_DARK = _rgb(pal.navy_dark)
    GOLD = _rgb(pal.gold)
    GOLD_L = _rgb(pal.gold_light)
    ALT = _rgb(pal.alt_row)

    _draw_header(slide, profile, matrix, page_info)

    funds = matrix.get("funds") or []
    start, end, is_last = page_info["start_row"], page_info["end_row"], page_info["is_last_page"]
    n_body_rows = end - start
    if n_body_rows == 0 and not is_last:
        return
    n_summary = 3 if is_last else 0
    n_rows = 1 + n_body_rows + n_summary
    n_cols = 1 + len(funds)

    tbl_top = 1.00
    tbl_bottom = 5.20
    tbl_h = tbl_bottom - tbl_top
    tbl_left = 0.35
    tbl_w = 9.3

    tbl = _add_table(slide, tbl_left, tbl_top, tbl_w, tbl_h, n_rows, n_cols)
    tbl.columns[0].width = _emu(1.00)
    rest_w = (tbl_w - 1.00) / len(funds)
    for c in range(len(funds)):
        tbl.columns[c + 1].width = _emu(rest_w)

    # Now we have room — use 2-line cells comfortably
    header_h = 0.38
    summary_h = 0.42
    body_h = (tbl_h - header_h - n_summary * summary_h) / max(n_body_rows, 1) if n_body_rows else 0
    tbl.rows[0].height = _emu(header_h)
    for r in range(1, 1 + n_body_rows):
        tbl.rows[r].height = _emu(body_h)
    for r in range(1 + n_body_rows, n_rows):
        tbl.rows[r].height = _emu(summary_h)

    # Header row
    _cell_fill(tbl.cell(0, 0), NAVY_DEEP)
    _cell_set(tbl.cell(0, 0), "#", size=11, bold=True, color=WHITE)
    for ci, f in enumerate(funds):
        cell = tbl.cell(0, ci + 1)
        _cell_fill(cell, NAVY_DEEP)
        label = f["name"]
        if _is_current_fund(label, matrix):
            label = f"{label} ★"
            _cell_set(cell, label, size=11, bold=True, color=GOLD_L)
        else:
            _cell_set(cell, label, size=11, bold=True, color=WHITE)

    # Body rows
    ordinals = ["1st","2nd","3rd","4th","5th","6th","7th","8th","9th","10th",
                "11th","12th","13th","14th","15th","16th","17th","18th","19th","20th"]
    for offset in range(n_body_rows):
        ri = start + offset
        row_idx = 1 + offset
        row_fill = ALT if (ri % 2 == 1) else WHITE
        _cell_fill(tbl.cell(row_idx, 0), row_fill)
        _cell_set(tbl.cell(row_idx, 0), ordinals[ri], size=10, bold=True, color=DARK_TEXT)
        for ci, f in enumerate(funds):
            cell = tbl.cell(row_idx, ci + 1)
            _cell_fill(cell, row_fill)
            c = _cell_for(f["name"], ri, matrix)
            if not c:
                _cell_set(cell, EMDASH, size=10, color=GRAY_LABEL)
            else:
                amt_str = _fmt_call_amount(c, profile)
                date_str = _short_date(c.get("date", ""))
                is_current = bool(c.get("is_current"))
                txt_color = GOLD if is_current else DARK_TEXT
                if is_current:
                    amt_str = f"{amt_str} ★"
                _cell_set(cell, amt_str, size=10, bold=is_current, color=txt_color,
                          line2=date_str, line2_color=txt_color)

    # Summary rows — only on last page
    if is_last:
        r = 1 + n_body_rows
        _cell_fill(tbl.cell(r, 0), GOLD); _cell_set(tbl.cell(r, 0), "Total Invested", size=10, bold=True, color=DARK_GOLD)
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), GOLD)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("total_invested")), size=10, bold=True, color=DARK_GOLD)
        r += 1
        _cell_fill(tbl.cell(r, 0), NAVY_DARK); _cell_set(tbl.cell(r, 0), "Total Committed", size=10, bold=True, color=WHITE)
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), NAVY_DARK)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("committed")), size=10, bold=True, color=WHITE)
        r += 1
        _cell_fill(tbl.cell(r, 0), WHITE); _cell_set(tbl.cell(r, 0), "Remaining", size=10, bold=True, color=DARK_TEXT)
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), WHITE)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("remaining")), size=10, bold=True, color=GREEN_AMT)

    _draw_footer(slide, profile, matrix, page_info)


# ═══════════════════════════════════════════════════════════════════════════
# ATH layout: funds_as_rows (paginated by fund)
# ═══════════════════════════════════════════════════════════════════════════

def build_slide3_ATH(slide, prs, data, profile: EntityProfile, matrix: dict, page_info: dict):
    pal = profile.palette
    NAVY_DEEP = _rgb(pal.navy_deep)
    GOLD = _rgb(pal.gold)
    ALT = _rgb(pal.alt_row)

    _draw_header(slide, profile, matrix, page_info)

    all_funds = matrix.get("funds") or []
    start, end, is_last = page_info["start_row"], page_info["end_row"], page_info["is_last_page"]
    funds_on_page = all_funds[start:end]
    if not funds_on_page and not is_last:
        return

    # Determine number of call columns from the data
    cbf = matrix.get("calls_by_fund") or {}
    n_calls = max((len(v) for v in cbf.values()), default=0)
    if n_calls == 0:
        n_calls = 1

    n_cols = 1 + 1 + n_calls + 2  # Fund | Committed | calls | TI | Remaining
    n_rows = 1 + len(funds_on_page) + (1 if is_last else 0)

    tbl_top = 1.00
    tbl_bottom = 5.20
    tbl_h = tbl_bottom - tbl_top
    tbl_left = 0.35
    tbl_w = 9.3

    tbl = _add_table(slide, tbl_left, tbl_top, tbl_w, tbl_h, n_rows, n_cols)
    fund_w, committed_w, ti_w, rem_w = 0.95, 1.00, 1.00, 1.00
    calls_total_w = tbl_w - fund_w - committed_w - ti_w - rem_w
    per_call_w = calls_total_w / n_calls if n_calls > 0 else 0
    tbl.columns[0].width = _emu(fund_w)
    tbl.columns[1].width = _emu(committed_w)
    for c in range(n_calls):
        tbl.columns[2 + c].width = _emu(per_call_w)
    tbl.columns[2 + n_calls].width = _emu(ti_w)
    tbl.columns[2 + n_calls + 1].width = _emu(rem_w)

    header_h = 0.38
    total_h = 0.42
    body_h = (tbl_h - header_h - (total_h if is_last else 0)) / max(len(funds_on_page), 1) if funds_on_page else 0
    tbl.rows[0].height = _emu(header_h)
    for r in range(1, 1 + len(funds_on_page)):
        tbl.rows[r].height = _emu(body_h)
    if is_last:
        tbl.rows[n_rows - 1].height = _emu(total_h)

    ordinals = ["1st","2nd","3rd","4th","5th","6th","7th","8th","9th","10th",
                "11th","12th","13th","14th","15th"]
    headers = ["Fund", "Committed"] + ordinals[:n_calls] + ["Total\nInvested", "Remaining"]
    for ci, h in enumerate(headers):
        cell = tbl.cell(0, ci)
        _cell_fill(cell, NAVY_DEEP)
        if "\n" in h:
            parts = h.split("\n")
            _cell_set(cell, parts[0], size=9, bold=True, color=WHITE, line2=parts[1], line2_color=WHITE)
        else:
            _cell_set(cell, h, size=9, bold=True, color=WHITE)

    for fi, f in enumerate(funds_on_page):
        row_idx = fi + 1
        row_fill = ALT if (fi % 2 == 1) else WHITE
        is_curr = _is_current_fund(f["name"], matrix)
        name_color = GOLD if is_curr else DARK_TEXT
        name_label = f"{f['name']} ★" if is_curr else f["name"]
        _cell_fill(tbl.cell(row_idx, 0), row_fill)
        _cell_set(tbl.cell(row_idx, 0), name_label, size=9, bold=True, color=name_color, align=PP_ALIGN.LEFT)
        _cell_fill(tbl.cell(row_idx, 1), row_fill)
        _cell_set(tbl.cell(row_idx, 1), _fmt_int(f.get("committed")), size=9, color=DARK_TEXT)
        for ci in range(n_calls):
            cell = tbl.cell(row_idx, 2 + ci)
            _cell_fill(cell, row_fill)
            c = _cell_for(f["name"], ci, matrix)
            if not c:
                _cell_set(cell, EMDASH, size=7, color=GRAY_LABEL)
            else:
                amt_str = _fmt_call_amount(c, profile)
                date_str = c.get("date", "")
                is_current_call = bool(c.get("is_current"))
                txt_color = GOLD if is_current_call else DARK_TEXT
                if is_current_call:
                    amt_str = f"{amt_str} ★"
                _cell_set(cell, amt_str, size=6, bold=is_current_call, color=txt_color,
                          line2=date_str, line2_color=txt_color)
        _cell_fill(tbl.cell(row_idx, 2 + n_calls), row_fill)
        _cell_set(tbl.cell(row_idx, 2 + n_calls), _fmt_int(f.get("total_invested")),
                  size=9, bold=True, color=DARK_TEXT)
        remaining_cell = tbl.cell(row_idx, 2 + n_calls + 1)
        _cell_fill(remaining_cell, row_fill)
        registered = next((rf for rf in profile.funds if rf.short.lower() == f["name"].lower()), None)
        rem_val = f.get("remaining")
        if registered and registered.excludes_from_remaining:
            _cell_set(remaining_cell, EMDASH, size=9, color=GRAY_LABEL)
        else:
            color = GREEN_AMT if (rem_val not in (None, "", 0)) else GRAY_LABEL
            if is_curr: color = GOLD
            _cell_set(remaining_cell, _fmt_int(rem_val), size=9, bold=True, color=color)

    if is_last:
        r = n_rows - 1
        for ci in range(n_cols):
            _cell_fill(tbl.cell(r, ci), GOLD)
        _cell_set(tbl.cell(r, 0), "TOTAL", size=10, bold=True, color=DARK_GOLD, align=PP_ALIGN.LEFT)
        total_committed = sum(_to_float_safe(f.get("committed")) for f in all_funds)
        total_invested  = sum(_to_float_safe(f.get("total_invested")) for f in all_funds)
        total_remaining = sum(_to_float_safe(f.get("remaining")) for f in all_funds
                              if not (next((rf for rf in profile.funds if rf.short.lower() == f["name"].lower()), None)
                                      and next((rf for rf in profile.funds if rf.short.lower() == f["name"].lower())).excludes_from_remaining))
        _cell_set(tbl.cell(r, 1), _fmt_int(total_committed), size=10, bold=True, color=DARK_GOLD)
        _cell_set(tbl.cell(r, 2 + n_calls), _fmt_int(total_invested), size=10, bold=True, color=DARK_GOLD)
        _cell_set(tbl.cell(r, 2 + n_calls + 1), _fmt_int(total_remaining), size=10, bold=True, color=DARK_GOLD)

    _draw_footer(slide, profile, matrix, page_info)


# ═══════════════════════════════════════════════════════════════════════════
# LPE layout: calls_as_rows_with_total (paginated)
# ═══════════════════════════════════════════════════════════════════════════

def build_slide3_LPE(slide, prs, data, profile: EntityProfile, matrix: dict, page_info: dict):
    pal = profile.palette
    NAVY_DEEP = _rgb(pal.navy_deep)
    NAVY_DARK = _rgb(pal.navy_dark)
    GOLD = _rgb(pal.gold)
    GOLD_L = _rgb(pal.gold_light)
    ALT = _rgb(pal.alt_row)

    _draw_header(slide, profile, matrix, page_info)

    funds = matrix.get("funds") or []
    start, end, is_last = page_info["start_row"], page_info["end_row"], page_info["is_last_page"]
    n_body_rows = end - start
    if n_body_rows == 0 and not is_last:
        return
    n_funds = len(funds)
    n_summary = 3 if is_last else 0
    n_rows = 1 + n_body_rows + n_summary
    n_cols = 1 + n_funds + 1            # # | funds | TOTAL

    tbl_top = 1.00
    tbl_bottom = 5.20
    tbl_h = tbl_bottom - tbl_top
    tbl_left = 0.35
    tbl_w = 9.3

    tbl = _add_table(slide, tbl_left, tbl_top, tbl_w, tbl_h, n_rows, n_cols)
    tbl.columns[0].width = _emu(0.95)
    rest_each = (tbl_w - 0.95) / (n_funds + 1)
    for c in range(n_funds + 1):
        tbl.columns[c + 1].width = _emu(rest_each)

    header_h = 0.40
    summary_h = 0.44
    body_h = (tbl_h - header_h - n_summary * summary_h) / max(n_body_rows, 1) if n_body_rows else 0
    tbl.rows[0].height = _emu(header_h)
    for r in range(1, 1 + n_body_rows):
        tbl.rows[r].height = _emu(body_h)
    for r in range(1 + n_body_rows, n_rows):
        tbl.rows[r].height = _emu(summary_h)

    _cell_fill(tbl.cell(0, 0), NAVY_DEEP)
    _cell_set(tbl.cell(0, 0), "#", size=12, bold=True, color=WHITE)
    for ci, f in enumerate(funds):
        cell = tbl.cell(0, ci + 1)
        _cell_fill(cell, NAVY_DEEP)
        label = f["name"]
        if _is_current_fund(label, matrix):
            label = f"{label} ★"
            _cell_set(cell, label, size=12, bold=True, color=GOLD_L)
        else:
            _cell_set(cell, label, size=12, bold=True, color=WHITE)
    total_col = n_funds + 1
    _cell_fill(tbl.cell(0, total_col), NAVY_DEEP)
    _cell_set(tbl.cell(0, total_col), "TOTAL", size=12, bold=True, color=WHITE)

    ordinals = ["1st","2nd","3rd","4th","5th","6th","7th","8th","9th","10th"]
    for offset in range(n_body_rows):
        ri = start + offset
        row_idx = 1 + offset
        row_fill = ALT if (ri % 2 == 1) else WHITE
        _cell_fill(tbl.cell(row_idx, 0), row_fill)
        _cell_set(tbl.cell(row_idx, 0), ordinals[ri], size=12, bold=True, color=DARK_TEXT)

        row_total = 0.0
        any_present = False
        for ci, f in enumerate(funds):
            cell = tbl.cell(row_idx, ci + 1)
            _cell_fill(cell, row_fill)
            c = _cell_for(f["name"], ri, matrix)
            if not c:
                _cell_set(cell, EMDASH, size=10, color=GRAY_LABEL)
            else:
                amt_str = _fmt_call_amount(c, profile)
                date_str = c.get("date", "")
                is_current = bool(c.get("is_current"))
                txt_color = GOLD if is_current else DARK_TEXT
                if is_current:
                    amt_str = f"{amt_str} ★"
                _cell_set(cell, amt_str, size=10, bold=is_current, color=txt_color,
                          line2=date_str, line2_color=txt_color)
                try:
                    n = float(str(c["amount"]).replace("$","").replace(",","").replace("(","-").replace(")",""))
                    if c.get("is_distribution") and n > 0: n = -n
                    row_total += n
                    any_present = True
                except (KeyError, TypeError, ValueError):
                    pass
        _cell_fill(tbl.cell(row_idx, total_col), row_fill)
        if any_present:
            _cell_set(tbl.cell(row_idx, total_col), _fmt_int(row_total),
                      size=11, bold=True, color=_rgb(pal.navy_dark))
        else:
            _cell_set(tbl.cell(row_idx, total_col), EMDASH, size=10, color=GRAY_LABEL)

    if is_last:
        r = 1 + n_body_rows
        _cell_fill(tbl.cell(r, 0), GOLD); _cell_set(tbl.cell(r, 0), "Total Invested", size=10, bold=True, color=DARK_GOLD, align=PP_ALIGN.LEFT)
        grand_invested = 0.0
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), GOLD)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("total_invested")), size=10, bold=True, color=DARK_GOLD)
            grand_invested += _to_float_safe(f.get("total_invested"))
        _cell_fill(tbl.cell(r, total_col), GOLD)
        _cell_set(tbl.cell(r, total_col), _fmt_int(grand_invested), size=10, bold=True, color=DARK_GOLD)

        r += 1
        _cell_fill(tbl.cell(r, 0), NAVY_DARK); _cell_set(tbl.cell(r, 0), "Total Committed", size=10, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        grand_committed = 0.0
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), NAVY_DARK)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("committed")), size=10, bold=True, color=WHITE)
            grand_committed += _to_float_safe(f.get("committed"))
        _cell_fill(tbl.cell(r, total_col), NAVY_DARK)
        _cell_set(tbl.cell(r, total_col), _fmt_int(grand_committed), size=10, bold=True, color=WHITE)

        r += 1
        _cell_fill(tbl.cell(r, 0), WHITE); _cell_set(tbl.cell(r, 0), "Remaining", size=10, bold=True, color=DARK_TEXT, align=PP_ALIGN.LEFT)
        grand_remaining = 0.0
        for ci, f in enumerate(funds):
            _cell_fill(tbl.cell(r, ci + 1), WHITE)
            _cell_set(tbl.cell(r, ci + 1), _fmt_int(f.get("remaining")), size=10, bold=True, color=GREEN_AMT)
            grand_remaining += _to_float_safe(f.get("remaining"))
        _cell_fill(tbl.cell(r, total_col), WHITE)
        _cell_set(tbl.cell(r, total_col), _fmt_int(grand_remaining), size=10, bold=True, color=GOLD)

    _draw_footer(slide, profile, matrix, page_info)


# ═══════════════════════════════════════════════════════════════════════════
# Placeholder
# ═══════════════════════════════════════════════════════════════════════════

def _placeholder(slide, profile: EntityProfile, msg: str):
    _shape(slide, 0.35, 1.10, 9.3, 3.5, _rgb(profile.palette.navy_mid))
    _add_text(slide, 0.55, 1.30, 9.0, 0.4,
              "Portfolio matrix not yet available", 16, bold=True, color=WHITE)
    _add_text(slide, 0.55, 1.75, 9.0, 2.5,
              msg, 11, color=_rgb("D8DEEA"))


# ═══════════════════════════════════════════════════════════════════════════
# Public dispatcher
# ═══════════════════════════════════════════════════════════════════════════

def build_slide3_page(slide, prs, data, profile: EntityProfile, page_info: dict):
    """Render one matrix page based on profile.slide3_layout."""
    matrix = data.get("portfolio_matrix") or {}
    layout = profile.slide3_layout
    if layout == "calls_as_rows":
        build_slide3_5E(slide, prs, data, profile, matrix, page_info)
    elif layout == "funds_as_rows":
        build_slide3_ATH(slide, prs, data, profile, matrix, page_info)
    elif layout == "calls_as_rows_with_total":
        build_slide3_LPE(slide, prs, data, profile, matrix, page_info)
    else:
        _placeholder(slide, profile, f"Unknown slide3 layout '{layout}'.")
