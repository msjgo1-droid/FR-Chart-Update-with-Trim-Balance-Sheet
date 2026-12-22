"""
FR TRIM Auto-Fill Engine
------------------------
Takes one or more "Balance Sheet" workbooks (each covering a single style,
sheet named after the style number) and one "FR (Friday Review)" chart
workbook, and fills in the TRIM section of the FR chart for each style
using data pulled from that style's Balance Sheet.

Core rules (confirmed with the user, most recent version):
- Pulls 7 fields per trim line: Item/Color, Qty Needed, Stock, Shipped Qty,
  ETD, ETA, AWB#(Tracking#) - from the Balance Sheet's "GENERAL TRIM" /
  "SPECIAL TRIM..." item table.
- Every column - on BOTH the Balance Sheet side and the FR chart side - is
  found by MEANING (keyword matching on header text), never by a fixed
  column number or row position, because column order and exact wording
  both vary between files (e.g. "Tracking#" vs "AWB#", "Shipped Qty" vs
  "QTY (PCS)", or a completely different column order inside the "1st
  order and ship date" block).
- The FR chart's TRIM group is found by any header cell whose text
  contains "trim" (so "TRIM", "TRIM SCHEDULE", etc. all match). Whatever
  recognizable sub-columns already exist below it are reused as-is
  (never reordered, so no real data already there ever moves); any of the
  7 fields that are missing get a new column appended.
- A line for a shipment leg (1st order, 2nd order) is only added when at
  least one of its ETD/ETA/Tracking#/Shipped Qty values is filled in -
  skipped entirely if all four are blank. Qty Needed/Stock are per-item
  (not per-shipment), so they ride along on whichever lines do get added.
- Items whose name contains "hangtag" are split into one line PER SIZE
  sub-row; everything else is one line per item block (Qty
  Needed/Stock/Shipped Qty summed across the block's rows when needed).
- Destination: the FR chart's TRIM area, normally one merged cell per
  style, one column wide. This tool unmerges it and turns it into a real
  bordered grid: 7 columns x N rows. If the style's existing row block is
  shorter than N, extra rows are inserted (with formulas + merges for the
  whole sheet safely adjusted).
"""
import re
import io
import json
import copy
import colorsys
import zipfile
import datetime
import posixpath
import xml.etree.ElementTree as ET
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill

# Bumped on every real behavior change, shown in the app's own UI
# (app.py) so it's possible to tell at a glance whether a deployed
# Streamlit app is actually running this exact copy of engine.py, or an
# older one left over from before a replaced file - a mismatch here has
# been the cause of several rounds of "I already fixed that" confusion.
ENGINE_VERSION = "2026-12-22.1"

CELL_REF_RE = re.compile(r'(\$?)([A-Za-z]{1,3})(\$?)(\d+)')

# Canonical order for a freshly-built TRIM grid, and the label written for
# each field. "item" is always first (it anchors the whole section); the
# other 6 follow the order the user asked for.
TRIM_FIELD_ORDER = ["item", "needed_qty", "stock", "shipped_qty", "etd", "eta", "tracking", "remark"]
TRIM_FIELD_LABELS = {
    "item": "Item",
    "needed_qty": "Qty Needed",
    "stock": "Stock",
    "shipped_qty": "Shipped Qty",
    "etd": "ETD",
    "eta": "ETA",
    "tracking": "AWB#(Tracking#)",
    "remark": "REMARK",
}


def _classify_trim_field(text):
    """Classify a header cell's text into one of our 7 trim-field
    meanings, by keyword/substring - never by exact wording or position,
    since this has to match differently-worded columns across files
    (e.g. 'Tracking#' vs 'AWB#', 'Shipped Qty' vs 'QTY (PCS)', 'Qty
    Needed' vs 'QTY NEEDED'). Returns one of TRIM_FIELD_ORDER, or None."""
    if text is None:
        return None
    t = str(text).strip().lower()
    if not t:
        return None
    # Most specific keywords first, so e.g. "QTY NEEDED" doesn't fall
    # through to the generic "qty" -> shipped_qty catch-all below.
    if "remark" in t:
        return "remark"
    if "need" in t:
        return "needed_qty"
    if "stock" in t:
        return "stock"
    if "awb" in t or "track" in t:
        return "tracking"
    if "etd" in t:
        return "etd"
    if "eta" in t:
        return "eta"
    if "ship" in t and ("qty" in t or "quantity" in t or "q'ty" in t):
        return "shipped_qty"
    if "item" in t:
        return "item"
    if "qty" in t or "quantity" in t or "q'ty" in t:
        return "shipped_qty"
    return None


# --------------------------------------------------------------------------
# buy-month detection + non-destructive REMARK append
# --------------------------------------------------------------------------
# One FR chart very often combines more than one month's buy (e.g. an
# "OCT+NOV BUY" sheet), and the FR chart itself has no reliable way to show,
# per style, which month that style's own Balance Sheet actually belongs to.
# Each Balance Sheet marks this with a plain "<month> buy" phrase somewhere
# near its own header info (the same field the FR chart itself calls
# "BUYING TRACK") - found here by meaning, the same way every other field in
# this file is, so it keeps working regardless of exactly where that phrase
# sits on a given Balance Sheet.

_MONTH_BUY_RE = re.compile(
    r'\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|'
    r'sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?\s*buy\b',
    re.IGNORECASE,
)
# Some Balance Sheets don't write the word "buy" at all - instead they have a
# column headed "ORDER" whose cells hold a short code plus a dash plus a bare
# month abbreviation (e.g. "AA -NOV", "AA - NOV"). That same column is often
# reused further down the sheet for an unrelated item-description table, so
# this pattern is only trusted when found inside a column whose own header
# says "ORDER" or "BUYING TRACK" - never from a blind whole-sheet scan, to
# avoid matching unrelated hyphenated text (dates, material codes, etc.).
_MONTH_CODE_DASH_RE = re.compile(
    r'\b[A-Za-z]{1,6}\s*-\s*(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|'
    r'sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b',
    re.IGNORECASE,
)
_MONTH_NAMES = {
    "jan": "Jan", "feb": "Feb", "mar": "Mar", "apr": "Apr", "may": "May", "jun": "Jun",
    "jul": "Jul", "aug": "Aug", "sep": "Sep", "oct": "Oct", "nov": "Nov", "dec": "Dec",
}


def _normalize_buy_month(month_token):
    return _MONTH_NAMES.get(month_token.strip().lower()[:3])


def detect_buy_month(bs_ws, max_row=200, max_col=60):
    """Scans a style's Balance Sheet for which month's buy it belongs to.
    Two real-world conventions are supported: (1) a plain "Nov buy" / "Oct
    buy" phrase anywhere near a "BUYING TRACK" header, and (2) a column
    headed "ORDER" whose cells hold a short code + dash + bare month
    abbreviation (e.g. "AA -NOV") - common on Balance Sheets that share
    that same column with an unrelated item-description table further
    down, so the dash+month pattern is only trusted inside a column headed
    "ORDER"/"BUYING TRACK", never from a blind whole-sheet scan. Failing
    both, the whole sheet is scanned for the plain "<month> buy" phrase so
    this still works on a differently laid out sheet. Returns a normalized
    "Oct buy" / "Nov buy" / ... string, or None if nothing is found."""
    last_row = min(max_row, bs_ws.max_row or 0)
    last_col = min(max_col, bs_ws.max_column or 0)

    # Columns whose own header names this field, under either convention.
    label_cols = []
    track_label_cells = []
    for r in range(1, min(10, last_row) + 1):
        for c in range(1, last_col + 1):
            v = bs_ws.cell(row=r, column=c).value
            if v is None:
                continue
            vs = str(v).strip().lower()
            if vs == "order":
                label_cols.append(c)
            elif "buying track" in vs:
                track_label_cells.append((r, c))

    for (r, c) in track_label_cells:
        for rr, cc in ((r, c + 1), (r + 1, c), (r, c)):
            v = bs_ws.cell(row=rr, column=cc).value
            if v is None:
                continue
            m = _MONTH_BUY_RE.search(str(v))
            if m:
                norm = _normalize_buy_month(m.group(1))
                if norm:
                    return f"{norm} buy"
        label_cols.append(c)

    for c in label_cols:
        for r in range(1, last_row + 1):
            v = bs_ws.cell(row=r, column=c).value
            if v is None:
                continue
            vstr = str(v)
            m = _MONTH_BUY_RE.search(vstr) or _MONTH_CODE_DASH_RE.search(vstr)
            if m:
                norm = _normalize_buy_month(m.group(1))
                if norm:
                    return f"{norm} buy"

    for r in range(1, last_row + 1):
        for c in range(1, last_col + 1):
            v = bs_ws.cell(row=r, column=c).value
            if v is None:
                continue
            m = _MONTH_BUY_RE.search(str(v))
            if m:
                norm = _normalize_buy_month(m.group(1))
                if norm:
                    return f"{norm} buy"
    return None


_NUMBERED_LINE_RE = re.compile(r'^\s*(\d+)\s*[\.\):]\s*')


def append_remark_text(existing, addition):
    """Combines `existing` (whatever is already in a REMARK cell - a
    previous run's Balance-Sheet-pulled note, a hand-typed one, or both)
    with `addition` (this run's new text for that same cell) WITHOUT ever
    deleting `existing`: if `addition` is blank, or is already contained in
    `existing` (so re-running this tool on an unchanged Balance Sheet never
    piles up the same note twice), `existing` is returned unchanged;
    otherwise `addition` is appended as a new line, and every line gets a
    number (1., 2., ...) the moment there is more than one - so
    manually-written content always stays visible instead of being
    silently overwritten."""
    addition = (addition or "").strip()
    existing = (existing or "").strip()
    if not addition:
        return existing
    if not existing:
        return addition
    if addition.lower() in existing.lower():
        return existing
    lines = [l for l in existing.split("\n") if l.strip()]
    if lines and all(_NUMBERED_LINE_RE.match(l) for l in lines):
        last_num = max(int(_NUMBERED_LINE_RE.match(l).group(1)) for l in lines)
        return existing + f"\n{last_num + 1}. {addition}"
    return f"1. {existing}\n2. {addition}"


# --------------------------------------------------------------------------
# generic safe row/col insertion (openpyxl does not fix merges/formulas)
# --------------------------------------------------------------------------

def grow_block_insert_rows(ws, start_row, old_end_row, shortfall):
    """Insert `shortfall` rows right after old_end_row, growing the block
    that starts at start_row and previously ended at old_end_row.
    Any merge that exactly matches (start_row, old_end_row) grows with it;
    merges entirely below the insertion point shift down; formulas are
    patched the same way."""
    insert_at = old_end_row + 1
    merges = [(mc.min_row, mc.min_col, mc.max_row, mc.max_col) for mc in list(ws.merged_cells.ranges)]
    for m in merges:
        ws.unmerge_cells(start_row=m[0], start_column=m[1], end_row=m[2], end_column=m[3])

    formulas = []
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formulas.append((cell.row, cell.column, cell.value))

    ws.insert_rows(insert_at, amount=shortfall)

    def shift_ref_row(rn, belongs_to_block):
        if rn >= insert_at:
            return rn + shortfall
        if belongs_to_block and rn == old_end_row:
            return rn + shortfall
        return rn

    for (r, c, f) in formulas:
        belongs = (r == start_row)
        new_r = r + shortfall if r >= insert_at else r

        def repl(m, belongs=belongs):
            cd, col, rd, row = m.groups()
            return f"{cd}{col}{rd}{shift_ref_row(int(row), belongs)}"

        ws.cell(row=new_r, column=c).value = CELL_REF_RE.sub(repl, f)

    for (min_r, min_c, max_r, max_c) in merges:
        if min_r == start_row and max_r == old_end_row:
            nr = (start_row, min_c, old_end_row + shortfall, max_c)
        elif min_r >= insert_at:
            nr = (min_r + shortfall, min_c, max_r + shortfall, max_c)
        else:
            nr = (min_r, min_c, max_r, max_c)
        ws.merge_cells(start_row=nr[0], start_column=nr[1], end_row=nr[2], end_column=nr[3])


def insert_blank_row(ws, at_row):
    """Insert one wholly blank row at `at_row`, shifting every row from
    at_row downward by 1 (merges and formula references patched the same
    way grow_block_insert_rows does). Unlike grow_block_insert_rows, this
    is not tied to growing one specific block - a merge that starts at or
    below at_row shifts down whole; a merge that starts above and ends at
    or below at_row grows by 1 so it keeps covering its original rows
    plus the new blank one inserted in the middle of its span."""
    merges = [(mc.min_row, mc.min_col, mc.max_row, mc.max_col) for mc in list(ws.merged_cells.ranges)]
    for m in merges:
        ws.unmerge_cells(start_row=m[0], start_column=m[1], end_row=m[2], end_column=m[3])

    formulas = []
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formulas.append((cell.row, cell.column, cell.value))

    ws.insert_rows(at_row, amount=1)

    def shift_row(rn):
        return rn + 1 if rn >= at_row else rn

    for (r, c, f) in formulas:
        new_r = shift_row(r)

        def repl(m):
            cd, col, rd, row = m.groups()
            return f"{cd}{col}{rd}{shift_row(int(row))}"

        ws.cell(row=new_r, column=c).value = CELL_REF_RE.sub(repl, f)

    for (min_r, min_c, max_r, max_c) in merges:
        if min_r >= at_row:
            nr = (min_r + 1, min_c, max_r + 1, max_c)
        elif max_r >= at_row:
            nr = (min_r, min_c, max_r + 1, max_c)
        else:
            nr = (min_r, min_c, max_r, max_c)
        ws.merge_cells(start_row=nr[0], start_column=nr[1], end_row=nr[2], end_column=nr[3])


def _extend_header_across_new_row(ws, above_row, new_row, exclude_cols):
    """After a blank row has just been inserted at `new_row` (shifting
    everything from there down by one), every OTHER column's own header
    - everything except the trim field columns themselves, which get
    their own labels written separately - would otherwise show a stray
    blank cell where the new row landed, even though most of this sheet
    already treats its header as spanning two rows (e.g. the STYLE NO
    header's own existing 2-row merge). Re-merge whatever was sitting on
    `above_row` (the row right above the new one) down across the new
    row too, for every such column, so the sheet still reads as one
    continuous header instead of a broken one with a gap row."""
    thin = Side(style='thin', color='000000')
    for c in range(1, ws.max_column + 1):
        if c in exclude_cols:
            continue
        mc = find_merge_at(ws, above_row, c)
        if mc:
            if mc.max_row != above_row:
                continue  # already extends past above_row somehow - leave it
            fill = copy.copy(ws.cell(row=mc.min_row, column=mc.min_col).fill)
            ws.unmerge_cells(start_row=mc.min_row, start_column=mc.min_col,
                              end_row=mc.max_row, end_column=mc.max_col)
            ws.merge_cells(start_row=mc.min_row, start_column=mc.min_col,
                            end_row=new_row, end_column=mc.max_col)
            for cc in range(mc.min_col, mc.max_col + 1):
                ws.cell(row=new_row, column=cc).fill = fill
            continue
        v = ws.cell(row=above_row, column=c).value
        if v is not None and str(v).strip() != "":
            fill = copy.copy(ws.cell(row=above_row, column=c).fill)
            ws.merge_cells(start_row=above_row, start_column=c, end_row=new_row, end_column=c)
            ws.cell(row=new_row, column=c).fill = fill


def write_trim_banner_label(ws, banner_row, label_row, field_cols):
    """Rebuilds the trim header as TWO separate rows, as originally laid
    out in the chart: the banner text (e.g. "TRIM SCHEDULE") stays alone
    on `banner_row`, and the 7 field names are written as their own
    individual, bordered sub-column labels on `label_row` right below it
    - matching every other section's own two-row header style on this
    sheet (a banner row, then a label row). `label_row` is never used
    for a style's own data; fill_style_trim_grid always starts a style's
    actual trim rows at label_row + 1, the same way the sheet's other
    sections leave their own label row clear of data.
    By this point ensure_trim_fields has already widened the banner's
    own merge to span the full, final field_cols range."""
    grid_cols = sorted(field_cols.values())
    first_col, last_col = grid_cols[0], grid_cols[-1]
    thin = Side(style='thin', color='000000')

    mc = find_merge_at(ws, banner_row, first_col)
    anchor_row = mc.min_row if mc else banner_row
    anchor_col = mc.min_col if mc else first_col
    cell = ws.cell(row=anchor_row, column=anchor_col)
    existing = str(cell.value).split("\n")[0].strip() if cell.value else "TRIM SCHEDULE"
    cell.value = existing
    cell.font = Font(name="Calibri", size=20, bold=True)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    banner_fill = copy.copy(cell.fill)
    for cc in range(first_col, last_col + 1):
        c2 = ws.cell(row=anchor_row, column=cc)
        c2.border = Border(left=thin if cc == first_col else None,
                            right=thin if cc == last_col else None,
                            top=thin, bottom=thin)
        c2.fill = banner_fill

    # label_row may itself be covered by a leftover merge (e.g. an
    # earlier run's combined banner+label cell spanning down into it, or
    # a stray merge from the original template) - break any of those
    # apart first so each of the 7 label cells can be written and
    # bordered individually.
    for other in list(ws.merged_cells.ranges):
        if other.min_row <= label_row <= other.max_row \
                and other.max_col >= first_col and other.min_col <= last_col:
            ws.unmerge_cells(start_row=other.min_row, start_column=other.min_col,
                              end_row=other.max_row, end_column=other.max_col)

    # Same fill as the banner directly above, and the same large font
    # size used everywhere else on this chart, so the labels read
    # clearly instead of disappearing as small dark text on a plain
    # white background.
    for field in TRIM_FIELD_ORDER:
        col = field_cols[field]
        c = ws.cell(row=label_row, column=col)
        c.value = TRIM_FIELD_LABELS[field]
        c.font = Font(name="Calibri", size=20, bold=True)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        c.fill = banner_fill

    if ws.row_dimensions[anchor_row].height is None or ws.row_dimensions[anchor_row].height < 40:
        ws.row_dimensions[anchor_row].height = 40
    if ws.row_dimensions[label_row].height is None or ws.row_dimensions[label_row].height < 55:
        ws.row_dimensions[label_row].height = 55


def safe_insert_cols(ws, insert_at_col, amount):
    """insert_cols that also fixes merged-cell column references (openpyxl
    does not do this on its own) and best-effort shifts column widths."""
    merges = [(mc.min_row, mc.min_col, mc.max_row, mc.max_col) for mc in list(ws.merged_cells.ranges)]
    for m in merges:
        ws.unmerge_cells(start_row=m[0], start_column=m[1], end_row=m[2], end_column=m[3])

    ws.insert_cols(insert_at_col, amount=amount)

    for (min_r, min_c, max_r, max_c) in merges:
        if min_c >= insert_at_col:
            nr = (min_r, min_c + amount, max_r, max_c + amount)
        elif max_c >= insert_at_col:
            nr = (min_r, min_c, max_r, max_c + amount)
        else:
            nr = (min_r, min_c, max_r, max_c)
        ws.merge_cells(start_row=nr[0], start_column=nr[1], end_row=nr[2], end_column=nr[3])

    old_dims = {k: v.width for k, v in ws.column_dimensions.items() if v.width}
    for k in list(old_dims.keys()):
        try:
            idx = column_index_from_string(k)
        except Exception:
            continue
        if idx >= insert_at_col + amount:
            ws.column_dimensions[get_column_letter(idx)].width = old_dims[k]


# --------------------------------------------------------------------------
# Balance Sheet parsing
# --------------------------------------------------------------------------

def find_label_cell(ws, text, max_row=90, max_col=50, mode="eq"):
    text_l = text.strip().lower()
    for r in range(1, min(max_row, ws.max_row) + 1):
        for c in range(1, min(max_col, ws.max_column) + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            vs = str(v).strip().lower()
            if mode == "eq" and vs == text_l:
                return r, c
            if mode == "startswith" and vs.startswith(text_l):
                return r, c
            if mode == "contains" and text_l in vs:
                return r, c
    return None


def get_style_number(ws):
    title = ws.title.strip()
    if title.lstrip("-").isdigit():
        return int(title) if title.isdigit() else title
    loc = find_label_cell(ws, "STYLE", max_row=5, mode="eq")
    if loc:
        r, c = loc
        v = ws.cell(row=r + 1, column=c).value
        if v is not None:
            return v
    return None


def _style_number_key(v):
    """Normalizes a style number for matching a Balance Sheet's own style
    number against whatever is sitting in the FR chart's STYLE NO column
    for that row - needed because a "SEEDING & SPECIAL" style block often
    has more than just the bare number typed into that one cell (e.g.
    "1181432\n\n\nSCREEN PRINTED" or "1181430\n\nSCREEN PRINTED\n", a
    process note on its own line below the number). Only the LEADING
    number is ever the style number; anything after it on the same cell
    is a note, never part of the number, so it is never required to
    match. Returns None for a value with no number in it at all, so a
    genuinely different cell never matches by accident."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        iv = int(v)
        return str(iv) if iv == v else str(v)
    s = str(v).strip()
    if not s:
        return None
    m = re.match(r'\s*(\d+)', s)
    if m:
        # A letter immediately after the digits, with no separator at all
        # (e.g. "1187345A"), is a DIFFERENT, distinct style identifier -
        # a running-change/alternate-colorway variant of style 1187345,
        # never the same style with a note attached - so this must never
        # collapse the two together. A real process note always has at
        # least a space/newline/punctuation before its own text (e.g.
        # "1181432\n\n\nSCREEN PRINTED"), which this still matches fine.
        rest = s[m.end():]
        if rest[:1].isalpha():
            return None
        return str(int(m.group(1)))
    return None


def _style_cell_tokens(v):
    """Splits a STYLE NO cell's value into its individual style-number
    tokens. Almost always just one token (a plain single-style cell, with
    or without its own trailing process note) - but a block can be a
    deliberately MERGED one that a person built by hand to cover more than
    one real style at once (e.g. an Asia-fit base style and its Global-fit
    "A" running-change variant, written together as "1188870/1188870A" or
    "1187345/\n1187345A"), so this also splits on "/" and newlines (the
    only separators ever used for that) and returns every non-empty piece,
    each still exactly as typed."""
    if v is None:
        return []
    parts = re.split(r'[/\n]+', str(v))
    return [p for p in (p.strip() for p in parts) if p]


def _style_value_matches(v, style_number, want_key):
    """One tier of the match a STYLE NO cell's raw value `v` can satisfy
    against a Balance Sheet's own `style_number` (`want_key` is
    `_style_number_key(style_number)`, computed once by the caller) -
    factored out so both the single-cell check and the split-apart-a-
    merged-cell check (see _style_cell_tokens) use the exact same rules."""
    if v is None:
        return False
    if v == style_number or (isinstance(v, (int, float)) and isinstance(style_number, (int, float)) and v == style_number):
        return True
    if str(v).strip() == str(style_number).strip():
        return True
    # A "SEEDING & SPECIAL" style block often has more than just the bare
    # number in its STYLE NO cell (a process note on its own line below
    # it, e.g. "1181432\n\n\nSCREEN PRINTED") - matched by leading number
    # only, never requiring the rest of the cell to match too (see
    # _style_number_key).
    if want_key is not None and _style_number_key(v) == want_key:
        return True
    return False


def _find_style_row(ws, style_col, style_number):
    """Read-only search for the row holding `style_number` in `style_col`
    - the same matching rules fill_style_trim_grid's own row-finding loop
    uses (including the merged-cell "1188870/1188870A" case below), but
    without writing anything. Used by process() to decide, BEFORE any
    style is actually written, which Balance Sheets resolve to the exact
    same block - see process()'s own grouping step for why that matters."""
    want_key = _style_number_key(style_number)
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=style_col).value
        if _style_value_matches(v, style_number, want_key):
            return r
        if v is not None and ("/" in str(v) or "\n" in str(v)):
            if any(_style_value_matches(tok, style_number, want_key) for tok in _style_cell_tokens(v)):
                return r
    return None


def _scan_order_block(ws, sub_header_row, start_col, end_col_exclusive):
    """Classify each column in [start_col, end_col_exclusive) by meaning,
    for one '1st/2nd order and ship date' block. Column order inside the
    block can differ between Balance Sheet files, so each column is read
    independently rather than assumed to sit at a fixed offset from the
    block's own start column."""
    cols = {}
    for c in range(start_col, end_col_exclusive):
        v = ws.cell(row=sub_header_row, column=c).value
        field = _classify_trim_field(v)
        if field in ("etd", "eta", "tracking", "shipped_qty") and field not in cols:
            cols[field] = c
    return cols


def find_trim_section_layout(ws):
    """Locate the GENERAL TRIM item table and its key columns dynamically,
    by meaning rather than fixed position - this has to work across
    Balance Sheets whose "1st/2nd order and ship date" sub-columns are in
    a different order, and which may or may not have "QTY NEEDED" /
    "STOCK" columns at all."""
    loc = find_label_cell(ws, "GENERAL TRIM", mode="contains")
    if not loc:
        return None
    header_row, _ = loc
    data_start = header_row + 2  # header_row = labels, +1 = sub-labels (ETD/ETA/..), +2 = first data row

    col_item = None
    col_size = None
    col_1st = None
    col_2nd = None
    needed_qty_col = None
    stock_col = None
    col_mill = None
    col_code = None
    col_remark = None
    for c in range(1, min(60, ws.max_column) + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is None:
            continue
        vs = str(v).strip().lower()
        if col_item is None and vs.startswith("item"):
            col_item = c
        if col_size is None and vs == "size":
            col_size = c
        if col_1st is None and "1st order" in vs:
            col_1st = c
        if col_2nd is None and "2nd order" in vs:
            col_2nd = c
        # Qty Needed / Stock are per-item, not per-shipment-leg, so they
        # live alongside the item/size columns rather than inside the
        # 1st/2nd order blocks - found anywhere on this same header row.
        if needed_qty_col is None and "need" in vs:
            needed_qty_col = c
        if stock_col is None and "stock" in vs:
            stock_col = c
        # Mill/Supplier name and the material supplier code, used to
        # annotate each item's name in the FR chart, e.g.
        # "Zipper(YKK,C-29192)" - found by meaning, since "code" alone
        # reliably picks the supplier-code column (e.g. "Material
        # suppier code" [sic]) apart from an unrelated ID column, and
        # "mill" picks the supplier-name column (e.g. "MILL/ SUPPLIER").
        if col_mill is None and "mill" in vs:
            col_mill = c
        if col_code is None and "code" in vs:
            col_code = c
        if col_remark is None and "remark" in vs:
            col_remark = c

    if col_item is None:
        return None

    # REMARK usually sits well to the right of the order-leg block(s) - in
    # practice past this scan's normal 60-column cap on some wider sheets
    # - and a few sheets label it one row down (beside the order legs' own
    # ETD/ETA/Tracking sub-headers) instead of on header_row itself. Both
    # are tried, widening the search, before giving up on it entirely -
    # a sheet with no REMARK column at all just leaves this None, same as
    # any other optional field.
    if col_remark is None:
        for scan_row in (header_row, header_row + 1):
            for c in range(1, min(120, ws.max_column) + 1):
                v = ws.cell(row=scan_row, column=c).value
                if v is not None and "remark" in str(v).strip().lower():
                    col_remark = c
                    break
            if col_remark is not None:
                break

    sub_header_row = header_row + 1
    order1 = {}
    order2 = {}
    if col_1st:
        end_excl = col_2nd if col_2nd else min(col_1st + 8, ws.max_column + 1)
        order1 = _scan_order_block(ws, sub_header_row, col_1st, end_excl)
    if col_2nd:
        end_excl = min(col_2nd + 8, ws.max_column + 1)
        for c in range(col_2nd + 1, min(60, ws.max_column) + 1):
            v = ws.cell(row=header_row, column=c).value
            if v and ("order" in str(v).strip().lower()):
                end_excl = c
                break
        order2 = _scan_order_block(ws, sub_header_row, col_2nd, end_excl)

    layout = dict(
        header_row=header_row,
        data_start=data_start,
        data_end=ws.max_row,
        col_item=col_item,
        col_size=col_size,
        needed_qty_col=needed_qty_col,
        stock_col=stock_col,
        col_mill=col_mill,
        col_code=col_code,
        col_remark=col_remark,
        order1=order1,
        order2=order2,
    )
    return layout


_EXCEL_ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!"}


_TEXT_DATE_MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}
# A Balance Sheet's ETD/ETA cell is sometimes not a real date at all but a
# short free-text note instead - typically because the exact date isn't
# firm yet and a mill/PI note like "est. ready on 16 Dec." gets typed
# straight into the ETD column (often duplicating part of a neighboring
# PI/note cell - what reads as the date having been "combined across
# cells"). Either "<day> <month>" or "<month> <day>" order is matched,
# any separator, ordinal suffix, case, or short/long month spelling.
_TEXT_DATE_RE = re.compile(
    r'\b(\d{1,2})(?:st|nd|rd|th)?\s*[-/.,]?\s*'
    r'(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b'
    r'|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s*[-/.,]?\s*'
    r'(\d{1,2})(?:st|nd|rd|th)?\b',
    re.IGNORECASE,
)


def _parse_text_date(v):
    """Best-effort fallback for an ETD/ETA value that isn't a real date -
    pulls a "<day> <month>" or "<month> <day>" pattern out of free text
    (e.g. "est. ready on 16 Dec.") and returns it in the same "M/D" shape
    a genuine date would get from _fmt_date. None if `v` isn't a string or
    no such pattern is found."""
    if not isinstance(v, str):
        return None
    m = _TEXT_DATE_RE.search(v)
    if not m:
        return None
    if m.group(1) and m.group(2):
        day, mon = m.group(1), m.group(2)
    elif m.group(3) and m.group(4):
        mon, day = m.group(3), m.group(4)
    else:
        return None
    month_num = _TEXT_DATE_MONTHS.get(mon.strip().lower()[:3])
    if not month_num:
        return None
    try:
        day_num = int(day)
    except ValueError:
        return None
    if not (1 <= day_num <= 31):
        return None
    return f"{month_num}/{day_num}"


def _fmt_date(v):
    """Returns a clean month/day for a genuine date value, or - failing
    that - for a free-text note that clearly spells one out (see
    _parse_text_date). A Balance Sheet's ETD/ETA cell can also have
    unrelated stray text typed into it by mistake (a tracking note, "IN
    FAC", a broken formula's #REF! error) - none of that contains a
    recognizable date, so it's dropped rather than passed through as-is."""
    if isinstance(v, datetime.datetime):
        return f"{v.month}/{v.day}"
    if isinstance(v, datetime.date):
        return f"{v.month}/{v.day}"
    return _parse_text_date(v) or ""


def _clean(v):
    if v is None:
        return ""
    s = str(v).replace("\n", " ").strip()
    if s in _EXCEL_ERRORS:
        return ""
    return s


def _fmt_qty(vals):
    """Sum only genuinely numeric values. A broken formula can leave a
    quantity cell holding an error string (#REF!, #VALUE!, ...) instead
    of a number - that and any other non-numeric stray text is dropped
    entirely rather than carried into the output, since a quantity
    field should only ever show a number."""
    nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if not nums:
        return ""
    return f"{sum(nums):,.0f}"


def _qty_is_zero(vals):
    """True only when every genuinely-numeric value among `vals` is
    present and they sum to exactly 0 - i.e. Qty Needed was actually
    entered as zero, not just left blank (a blank Qty Needed says
    nothing either way, so it never skips a line on its own)."""
    nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if not nums:
        return False
    return sum(nums) == 0


def _has_value(v):
    return v is not None and str(v).strip() != ""


def _any_filled(*vals):
    """True if at least one of the given raw values is non-blank. Column
    positions are never assumed here - callers always pass the values found
    via the dynamically-detected ETD/ETA/Tracking#/Shipped-Qty columns for
    that shipment leg, since column numbers differ between Balance Sheet
    files."""
    return any(_has_value(v) for v in vals)


# Order that a workbook theme's 12 named colors (dk1/lt1/dk2/lt2/accent1-6/
# hlink/folHlink, as listed in theme1.xml's <a:clrScheme>) map to the
# small integer `theme` index a cell's fgColor actually stores - these are
# NOT the same order (Excel swaps the first two pairs), so resolving a
# theme color correctly means reading it through THIS order, never the
# clrScheme's own document order.
_THEME_STYLE_INDEX_ORDER = ["lt1", "dk1", "lt2", "dk2",
                            "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
                            "hlink", "folHlink"]


def _parse_theme_colors(wb):
    """Returns the workbook's 12 theme colors (6-char RGB hex, no alpha),
    already reordered to match the `theme` index used by a cell's
    fgColor/bgColor - i.e. theme_colors[cell_fg.theme] is directly usable.
    None if the workbook carries no theme or it can't be parsed (a cell
    fill that turns out to reference a theme color is then left alone,
    never guessed at)."""
    raw = getattr(wb, "loaded_theme", None)
    if not raw:
        return None
    try:
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        root = ET.fromstring(raw)
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is None:
            return None
        by_tag = {}
        for tag in ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
                    "accent4", "accent5", "accent6", "hlink", "folHlink"]:
            el = scheme.find("a:" + tag, ns)
            if el is None:
                return None
            srgb = el.find("a:srgbClr", ns)
            if srgb is not None:
                by_tag[tag] = srgb.get("val")
            else:
                sysClr = el.find("a:sysClr", ns)
                if sysClr is None:
                    return None
                by_tag[tag] = sysClr.get("lastClr")
        return [by_tag[tag] for tag in _THEME_STYLE_INDEX_ORDER]
    except Exception:
        return None


def _apply_tint(rgb6, tint):
    """Standard Excel/OOXML tint formula: lighten (tint > 0) or darken
    (tint < 0) a base color by adjusting its HLS lightness, same
    transform Excel itself applies to render a theme color's tinted
    variants - this is what turns one plain theme base color (e.g. a
    light gray "lt2") into the many different shades actually seen on
    cells (a pale wash for one column, a visibly darker gray for
    another), all from the same underlying theme."""
    try:
        r = int(rgb6[0:2], 16) / 255.0
        g = int(rgb6[2:4], 16) / 255.0
        b = int(rgb6[4:6], 16) / 255.0
    except (ValueError, IndexError):
        return rgb6
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = l * (1.0 + tint)
    else:
        l = l * (1.0 - tint) + tint
    r2, g2, b2 = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
    return "%02X%02X%02X" % (round(r2 * 255), round(g2 * 255), round(b2 * 255))


def _resolve_fill_color(cell, theme_colors):
    """Return the cell's actual solid-fill color as an 8-char ARGB hex
    string (ready to hand straight to PatternFill), resolving a
    theme-based fill (base theme color + tint) to its real displayed
    RGB exactly the way Excel itself would render it - or None if the
    cell has no fill, or its fill (plain or resolved) is effectively
    white/transparent, i.e. no visible color at all.

    This is a literal, unconditional mirror of whatever color sits in
    that one cell - never filtered by what kind of color it is or how
    common it is elsewhere in the column. Whichever cells the Balance
    Sheet happens to color (all of them, a handful, any shade) carry
    that same color over one-for-one; a cell the Balance Sheet leaves
    uncolored stays uncolored here too."""
    if cell is None:
        return None
    try:
        fill = cell.fill
        if fill is None or fill.patternType != "solid":
            return None
        fg = fill.fgColor
        if fg is None:
            return None
        if fg.type == "rgb":
            rgb = fg.rgb
            if not rgb or not isinstance(rgb, str):
                return None
            rgb = rgb.upper()
            if rgb in ("00000000", "FFFFFFFF"):
                return None
            return rgb
        if fg.type == "theme" and theme_colors is not None:
            theme_idx = fg.theme
            if theme_idx is None or not (0 <= theme_idx < len(theme_colors)):
                return None
            resolved = _apply_tint(theme_colors[theme_idx], fg.tint or 0.0)
            if resolved.upper() == "FFFFFF":
                return None
            return "FF" + resolved.upper()
        return None
    except Exception:
        return None


def _capture_fill(cell, theme_colors):
    """Thin, descriptively-named wrapper around _resolve_fill_color -
    kept as its own name since every call site below reads as
    "capture this cell's fill for carrying over.\""""
    return _resolve_fill_color(cell, theme_colors)


def _block_fill(ws, start, end, col, theme_colors):
    """Scan rows start..end in the given column and return the first
    cell's resolved fill color found, or None if none of them carry
    one. Used only for a field that is read once per multi-row ITEM
    BLOCK rather than per individual row (Qty Needed/Stock, and a
    leg's Shipped Qty when an item isn't split by size) - the block's
    rows normally share one color already (they're one merged note or
    one hand-colored group), so the first one found stands in for the
    whole block."""
    if col is None:
        return None
    for rr in range(start, end + 1):
        f = _capture_fill(ws.cell(row=rr, column=col), theme_colors)
        if f:
            return f
    return None


def extract_trim_rows(ws, layout, split_keyword="hangtag"):
    """Returns a list of dicts (one per TRIM_FIELD_ORDER field) for every
    line that should end up in the FR trim grid, following the confirmed
    rules. Qty Needed / Stock are per-item, so the same value rides along
    on both the 1st-order and 2nd-order line for that item when both
    exist; they never gate whether a line is included (only
    ETD/ETA/Tracking#/Shipped Qty do, per-leg)."""

    merges = list(ws.merged_cells.ranges)

    def find_merge(row, col):
        for mc in merges:
            if mc.min_row <= row <= mc.max_row and mc.min_col <= col <= mc.max_col:
                return mc
        return None

    def eff_cell(row, col):
        if col is None:
            return None
        mc = find_merge(row, col)
        if mc:
            return ws.cell(row=mc.min_row, column=mc.min_col)
        return ws.cell(row=row, column=col)

    def eff(row, col):
        c = eff_cell(row, col)
        return c.value if c is not None else None

    def block_span(row, col):
        mc = find_merge(row, col)
        if mc:
            return mc.min_row, mc.max_row
        return row, row

    col_item = layout["col_item"]
    col_size = layout["col_size"]
    needed_qty_col = layout["needed_qty_col"]
    stock_col = layout["stock_col"]
    col_mill = layout.get("col_mill")
    col_code = layout.get("col_code")
    col_remark = layout.get("col_remark")
    order1 = layout["order1"]
    order2 = layout["order2"]

    # Resolved once per Balance Sheet (not per cell) - every fill capture
    # below uses this to turn a theme-based color into its real RGB, so
    # a Balance Sheet's own color (whatever it is, on however many
    # cells) carries over to the FR chart exactly as it appears here;
    # nothing is excluded as "just background" - a cell the Balance
    # Sheet colors gets that color in the FR chart, a cell it leaves
    # plain stays plain, one-for-one, column-wide or a single cell.
    theme_colors = _parse_theme_colors(ws.parent)

    def eff_fill(row, col):
        return _capture_fill(eff_cell(row, col), theme_colors)

    # Every distinct item TYPE gets one sequential number (matching the
    # "1. CARE / 2. ZIPPER / ..." style already used by hand in these
    # charts) - same type, same number, even when it produces several
    # output lines (a Hangtag split into one line per size, or an item
    # with both a 1st- and 2nd-order leg). A different item (even a
    # closely related one, like "Polybag" vs "Polybag UPC Sticker")
    # always gets its own number.
    type_numbers = {}
    next_number = [1]

    def label_for(item_clean, start_row):
        if item_clean not in type_numbers:
            type_numbers[item_clean] = next_number[0]
            next_number[0] += 1
        mill = _clean(eff(start_row, col_mill))
        code = _clean(eff(start_row, col_code))
        if mill and code:
            suffix = f"({mill},{code})"
        elif mill or code:
            suffix = f"({mill or code})"
        else:
            suffix = ""
        return f"{type_numbers[item_clean]}. {item_clean}{suffix}"

    def leg_values_single_row(rr, order):
        etd_raw = eff(rr, order.get("etd"))
        eta_raw = eff(rr, order.get("eta"))
        track_raw = eff(rr, order.get("tracking"))
        qty_raw = ws.cell(row=rr, column=order["shipped_qty"]).value if order.get("shipped_qty") else None
        return etd_raw, eta_raw, track_raw, qty_raw

    def leg_fills_single_row(rr, order):
        etd_fill = eff_fill(rr, order.get("etd"))
        eta_fill = eff_fill(rr, order.get("eta"))
        track_fill = eff_fill(rr, order.get("tracking"))
        qty_fill = (_capture_fill(ws.cell(row=rr, column=order["shipped_qty"]), theme_colors)
                    if order.get("shipped_qty") else None)
        return etd_fill, eta_fill, track_fill, qty_fill

    def leg_values_block(start, end, order):
        etd_raw = eff(start, order.get("etd"))
        eta_raw = eff(start, order.get("eta"))
        track_raw = eff(start, order.get("tracking"))
        qtys_raw = [ws.cell(row=rr, column=order["shipped_qty"]).value
                    for rr in range(start, end + 1)] if order.get("shipped_qty") else []
        return etd_raw, eta_raw, track_raw, qtys_raw

    def leg_fills_block(start, end, order):
        etd_fill = eff_fill(start, order.get("etd"))
        eta_fill = eff_fill(start, order.get("eta"))
        track_fill = eff_fill(start, order.get("tracking"))
        qty_fill = _block_fill(ws, start, end, order.get("shipped_qty"), theme_colors)
        return etd_fill, eta_fill, track_fill, qty_fill

    rows_out = []
    r = layout["data_start"]
    last_row = layout["data_end"]

    while r <= last_row:
        item_val = eff(r, col_item)
        start, end = block_span(r, col_item)
        if item_val is not None and str(item_val).strip() != "":
            item_clean = _clean(item_val)
            # label_for() is only ever called once a leg is confirmed to
            # actually produce an output line (inside each _any_filled
            # check below) - never up front - so an item type that ends
            # up producing nothing (both legs empty) never consumes a
            # number, and the visible numbering never gets gaps in it.
            split_by_size = split_keyword in item_clean.lower()
            sub_rows = list(range(start, end + 1)) if (split_by_size and end > start) else None

            if sub_rows:
                for rr in sub_rows:
                    size = _clean(ws.cell(row=rr, column=col_size).value) if col_size else ""
                    needed_raw = ws.cell(row=rr, column=needed_qty_col).value if needed_qty_col else None
                    stock_raw = ws.cell(row=rr, column=stock_col).value if stock_col else None
                    needed_fmt = _fmt_qty([needed_raw])
                    stock_fmt = _fmt_qty([stock_raw])
                    needed_fill = (_capture_fill(ws.cell(row=rr, column=needed_qty_col), theme_colors)
                                   if needed_qty_col else None)
                    stock_fill = (_capture_fill(ws.cell(row=rr, column=stock_col), theme_colors)
                                  if stock_col else None)
                    item_fill = eff_fill(start, col_item)
                    # REMARK is one plain column (not per-shipment-leg), so
                    # each size sub-row reads its own remark cell directly,
                    # the same way its own Needed/Stock values are read.
                    remark_val = _clean(eff(rr, col_remark))
                    remark_fill = eff_fill(rr, col_remark)

                    # A Qty Needed of exactly 0 means this particular
                    # size/line genuinely isn't needed for this PO (not
                    # just "not entered yet", which stays blank) - so it's
                    # left out of the FR chart entirely, same as if the
                    # Balance Sheet had no row for it at all.
                    if _qty_is_zero([needed_raw]):
                        continue

                    etd1, eta1, track1, qty1 = leg_values_single_row(rr, order1)
                    if _any_filled(etd1, eta1, track1, qty1):
                        etd1_fill, eta1_fill, track1_fill, qty1_fill = leg_fills_single_row(rr, order1)
                        base = label_for(item_clean, start)
                        label = f"{base} ({size})" if size else base
                        rows_out.append(dict(
                            item=label, needed_qty=needed_fmt, stock=stock_fmt,
                            shipped_qty=_fmt_qty([qty1]), etd=_fmt_date(etd1),
                            eta=_fmt_date(eta1), tracking=_clean(track1), remark=remark_val,
                            fills=dict(item=item_fill, needed_qty=needed_fill, stock=stock_fill,
                                       shipped_qty=qty1_fill, etd=etd1_fill, eta=eta1_fill, tracking=track1_fill,
                                       remark=remark_fill),
                        ))

                    if order2:
                        etd2, eta2, track2, qty2 = leg_values_single_row(rr, order2)
                        if _any_filled(etd2, eta2, track2, qty2):
                            etd2_fill, eta2_fill, track2_fill, qty2_fill = leg_fills_single_row(rr, order2)
                            base = label_for(item_clean, start)
                            label = f"{base} ({size})" if size else base
                            rows_out.append(dict(
                                item=f"{label}-2nd", needed_qty=needed_fmt, stock=stock_fmt,
                                shipped_qty=_fmt_qty([qty2]), etd=_fmt_date(etd2),
                                eta=_fmt_date(eta2), tracking=_clean(track2), remark=remark_val,
                                fills=dict(item=item_fill, needed_qty=needed_fill, stock=stock_fill,
                                           shipped_qty=qty2_fill, etd=etd2_fill, eta=eta2_fill, tracking=track2_fill,
                                           remark=remark_fill),
                            ))
            else:
                needed_raws = [ws.cell(row=rr, column=needed_qty_col).value
                               for rr in range(start, end + 1)] if needed_qty_col else []
                stock_raws = [ws.cell(row=rr, column=stock_col).value
                              for rr in range(start, end + 1)] if stock_col else []
                needed_fmt = _fmt_qty(needed_raws)
                stock_fmt = _fmt_qty(stock_raws)
                needed_fill = _block_fill(ws, start, end, needed_qty_col, theme_colors)
                stock_fill = _block_fill(ws, start, end, stock_col, theme_colors)
                item_fill = eff_fill(start, col_item)
                remark_val = _clean(eff(start, col_remark))
                remark_fill = eff_fill(start, col_remark)

                # Same rule as the per-size-line case above: Qty Needed
                # entered as exactly 0 means this item isn't needed for
                # this PO, so none of its lines go into the FR chart.
                if _qty_is_zero(needed_raws):
                    r = end + 1
                    continue

                etd1, eta1, track1, qtys1 = leg_values_block(start, end, order1)
                if _any_filled(etd1, eta1, track1, *qtys1):
                    etd1_fill, eta1_fill, track1_fill, qty1_fill = leg_fills_block(start, end, order1)
                    rows_out.append(dict(
                        item=label_for(item_clean, start), needed_qty=needed_fmt, stock=stock_fmt,
                        shipped_qty=_fmt_qty(qtys1), etd=_fmt_date(etd1),
                        eta=_fmt_date(eta1), tracking=_clean(track1), remark=remark_val,
                        fills=dict(item=item_fill, needed_qty=needed_fill, stock=stock_fill,
                                   shipped_qty=qty1_fill, etd=etd1_fill, eta=eta1_fill, tracking=track1_fill,
                                   remark=remark_fill),
                    ))

                if order2:
                    etd2, eta2, track2, qtys2 = leg_values_block(start, end, order2)
                    if _any_filled(etd2, eta2, track2, *qtys2):
                        etd2_fill, eta2_fill, track2_fill, qty2_fill = leg_fills_block(start, end, order2)
                        rows_out.append(dict(
                            item=f"{label_for(item_clean, start)}-2nd", needed_qty=needed_fmt, stock=stock_fmt,
                            shipped_qty=_fmt_qty(qtys2), etd=_fmt_date(etd2),
                            eta=_fmt_date(eta2), tracking=_clean(track2), remark=remark_val,
                            fills=dict(item=item_fill, needed_qty=needed_fill, stock=stock_fill,
                                       shipped_qty=qty2_fill, etd=etd2_fill, eta=eta2_fill, tracking=track2_fill,
                                       remark=remark_fill),
                        ))
        r = end + 1

    return rows_out


# --------------------------------------------------------------------------
# FR chart helpers
# --------------------------------------------------------------------------

def find_merge_at(ws, row, col):
    for mc in ws.merged_cells.ranges:
        if mc.min_row <= row <= mc.max_row and mc.min_col <= col <= mc.max_col:
            return mc
    return None


def find_fr_trim_anchor(ws, max_row=6, max_col=100):
    """Find the (row, col) of the header cell that anchors the real TRIM
    data-grid group - any cell whose text contains "trim"
    (case-insensitive), e.g. "TRIM", "TRIM SCHEDULE". A chart can have more
    than one cell mentioning "trim" (an unrelated "...TRIM DUE" deadline
    column, a wide combined "BULK FB/TRIM SCHEDULE" banner, and the real,
    narrower "TRIM SCHEDULE" group header can all exist on the same
    sheet), so every match in rows 1..max_row is collected and scored:
    the one whose own row's span IMMEDIATELY BELOW already contains
    recognizable sub-columns (item/qty/etd/eta/tracking/...) wins, since
    that is the real grid; on a tie (most often a brand-new file where no
    sub-columns exist yet for ANY candidate), a candidate whose text
    actually STARTS with "trim" wins next - a real section header is named
    "TRIM" / "TRIM SCHEDULE" / "TRIM TEST", while an incidental mention
    buried in a longer label ("HARD COPY + TRIM CARD + SAMPLE", "FB/TRIM
    DUE", "BULK FB/TRIM SCHEDULE") has some other word first; among several
    "starts with trim" candidates (e.g. a real "TRIM SCHEDULE" data-grid
    header sitting next to its own unrelated single-column "TRIM TEST"
    sibling), one that also says "schedule" wins next, since that is the
    actual grid name on every chart seen so far; only after all of that
    does the widest matching cell/merge win, since among otherwise-equal
    candidates the real group header still spans multiple columns while an
    unrelated single-column deadline label does not."""
    candidates = []
    for r in range(1, max_row + 1):
        for c in range(1, min(max_col, ws.max_column) + 1):
            v = ws.cell(row=r, column=c).value
            if v and "trim" in str(v).strip().lower():
                candidates.append((r, c))
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]

    def score(cand):
        r, c = cand
        mc = find_merge_at(ws, r, c)
        if mc:
            c_start, c_end = mc.min_col, mc.max_col
        else:
            c_start, c_end = c, c
        sub_row = r + 1
        field_count = 0
        for cc in range(c_start, c_end + 1):
            if _classify_trim_field(ws.cell(row=sub_row, column=cc).value):
                field_count += 1
        width = c_end - c_start + 1
        text = str(ws.cell(row=r, column=c).value).strip().lower()
        starts_with_trim = 1 if text.startswith("trim") else 0
        has_schedule = 1 if "schedule" in text else 0
        return (field_count, starts_with_trim, has_schedule, width, r, -c)

    return max(candidates, key=score)


def find_fr_layout(ws, meta_ws=None):
    """Find the STYLE NO column and the TRIM section anchor in the FR
    chart - "trim" appearing anywhere in a header cell's text, not a fixed
    word or row - and map out whichever of our 7 trim fields
    (item/needed_qty/stock/shipped_qty/etd/eta/tracking) already exist as
    real sub-columns there. Works whether the file has never been
    expanded, was expanded by an earlier version of this tool, or already
    has its own pre-built trim columns under different wording (e.g.
    "AWB#" instead of "Tracking#", "QTY (PCS)" instead of "Shipped Qty")
    - every column is recognized by meaning, never a fixed position or
    exact label text.
    Returns (style_col, trim_col, header_row, label_row, already_expanded,
    field_cols). `header_row` is the row the "trim" banner text itself
    sits on; `label_row` is the row right after that banner's own merge
    (its merge may span one row or several, e.g. a two-row-tall header
    banner like the sheet's other column headers) - this is where the 7
    field sub-labels either already sit (already_expanded) or should be
    written (fresh grid), and is deliberately NOT always header_row + 1,
    since that would land back inside a multi-row banner merge instead of
    the row right after it.

    `meta_ws` (optional) is this workbook's hidden `_frtrim_meta` sheet.
    The 7 field labels are written as their own per-column header text on
    `label_row` (write_trim_banner_label), so the text-scan below is
    normally all that's needed to tell an already-expanded grid apart
    from a brand-new one. When it still comes back empty (an edge case,
    e.g. a file whose label row text was altered by hand), this falls
    back to whatever field_cols layout this tool last saved for this
    exact sheet name in meta_ws (process() saves it after every run) -
    but only as a fallback, so a genuine fresh file (nothing saved yet)
    still correctly falls through to building a brand-new grid.
    """
    style_col = None
    for c in range(1, min(60, ws.max_column) + 1):
        v2 = ws.cell(row=2, column=c).value
        if v2 and "style" in str(v2).strip().lower():
            style_col = c
            break

    anchor = find_fr_trim_anchor(ws)
    if anchor is None:
        return style_col, None, None, None, False, {}

    header_row, header_col = anchor
    mc = find_merge_at(ws, header_row, header_col)
    trim_col = mc.min_col if mc else header_col
    label_row = (mc.max_row + 1) if mc else (header_row + 1)
    max_scan_col = min(trim_col + 30, ws.max_column + 10)

    def scan_fields(row):
        cols = {}
        c = trim_col
        blanks_in_a_row = 0
        while c <= max_scan_col:
            v = ws.cell(row=row, column=c).value
            field = _classify_trim_field(v)
            if field and field not in cols:
                cols[field] = c
                blanks_in_a_row = 0
            elif v is None or str(v).strip() == "":
                blanks_in_a_row += 1
                if blanks_in_a_row >= 3:
                    break
            else:
                blanks_in_a_row = 0
            c += 1
        return cols

    field_cols = scan_fields(label_row)
    # The row right after the banner's own merge is usually where the
    # sub-column labels sit, but a prior run of this tool may have
    # inserted an extra blank row between the banner and the labels
    # (ensure_dedicated_header_row, below) without the banner's own merge
    # growing to match - so if nothing classifies there, check the next
    # couple of rows too and use whichever actually has the labels,
    # instead of trusting the arithmetic blindly.
    if not field_cols:
        for extra in (1, 2):
            candidate = scan_fields(label_row + extra)
            if candidate:
                label_row += extra
                field_cols = candidate
                break

    if not field_cols and meta_ws is not None:
        cached = load_fr_layout_from_meta(meta_ws, ws.title)
        if cached:
            field_cols = cached

    already_expanded = "item" in field_cols
    return style_col, trim_col, header_row, label_row, already_expanded, field_cols


def setup_trim_grid_fresh(ws, trim_col, banner_row, label_row, style_col):
    """Brand-new TRIM section (never expanded by this tool, and no
    pre-existing hand-built sub-columns either): insert 6 columns after
    trim_col for the other 6 fields, building the full 7-column grid in
    canonical order, and (re)build the BULK FB / TRIM header banners with
    a divider border. `banner_row` is the row the original single "TRIM"
    banner text sits on (rebuilt here as two bits, "BULK FB" + "TRIM").
    The caller writes the 7 field sub-labels into `label_row` afterward
    (write_trim_banner_label); this function only builds the column grid
    and the banner row itself.

    The 2 columns immediately left of trim_col, and the 1 column
    immediately right of the new 7-column grid, are only folded into the
    rebuilt "BULK FB" / "TRIM" banners when they are still blank
    placeholders on `banner_row` - the layout this was originally written
    for (a single combined "BULK FB/TRIM..." banner over otherwise-unlabeled
    columns). Some charts instead already have their own distinct,
    already-labelled single-column sections right next to the trim grid
    (e.g. a separate "BULK FABRIC SCHEDULE" column with its own real
    fabric-notes content, a "FB TEST" column, a "TRIM TEST" column) - those
    must be left completely untouched rather than relabelled/merged away,
    or the trim grid ends up built on top of a neighboring section's own
    column instead of its own.
    Returns field_cols: {field: column}."""
    fb_fill = copy.copy(ws.cell(row=banner_row, column=trim_col).fill)

    bulk_start = trim_col - 2
    bulk_end = trim_col - 1
    bulk_has_own_header = bulk_start >= 1 and any(
        ws.cell(row=banner_row, column=cc).value not in (None, "")
        for cc in range(bulk_start, bulk_end + 1)
    )
    trailing_col = trim_col + 1
    trailing_has_own_header = ws.cell(row=banner_row, column=trailing_col).value not in (None, "")

    n_other = len(TRIM_FIELD_ORDER) - 1  # 6
    safe_insert_cols(ws, trim_col + 1, n_other)

    field_cols = {}
    for j, field in enumerate(TRIM_FIELD_ORDER):
        field_cols[field] = trim_col + j

    thin = Side(style='thin', color='000000')
    grid_last_col = trim_col + n_other   # last of our 7 columns
    # Only swallow the column right after the grid into the "TRIM" banner
    # when it was a blank placeholder (the combined-banner layout this was
    # written for) - a column that already carries its own header (e.g.
    # "TRIM TEST") keeps its own identity and is left out of the merge.
    trim_end = grid_last_col if trailing_has_own_header else grid_last_col + 1

    trim_start = trim_col

    for existing in list(ws.merged_cells.ranges):
        if existing.min_row == banner_row and trim_start <= existing.min_col <= trim_end:
            ws.unmerge_cells(start_row=existing.min_row, start_column=existing.min_col,
                              end_row=existing.max_row, end_column=existing.max_col)
    if not bulk_has_own_header:
        for existing in list(ws.merged_cells.ranges):
            if existing.min_row == banner_row and bulk_start <= existing.min_col <= bulk_end:
                ws.unmerge_cells(start_row=existing.min_row, start_column=existing.min_col,
                                  end_row=existing.max_row, end_column=existing.max_col)

    if bulk_start >= 1 and not bulk_has_own_header:
        ws.merge_cells(start_row=banner_row, start_column=bulk_start, end_row=banner_row, end_column=bulk_end)
        bulk_cell = ws.cell(row=banner_row, column=bulk_start)
        bulk_cell.value = "BULK FB"
        bulk_cell.font = Font(name="Calibri", size=20, bold=True)
        bulk_cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)

    ws.merge_cells(start_row=banner_row, start_column=trim_start, end_row=banner_row, end_column=trim_end)
    trim_cell = ws.cell(row=banner_row, column=trim_start)
    trim_cell.value = "TRIM"
    trim_cell.font = Font(name="Calibri", size=20, bold=True)
    trim_cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)

    fill_start = bulk_start if (bulk_start >= 1 and not bulk_has_own_header) else trim_start
    left_edge = fill_start
    right_edge = trim_end
    for cc in range(fill_start, trim_end + 1):
        cell = ws.cell(row=banner_row, column=cc)
        cell.fill = fb_fill
        left = thin if cc == left_edge else None
        right = thin if cc == right_edge else None
        cell.border = Border(left=left, right=right, top=thin, bottom=thin)

    widths = {
        field_cols["item"]: 30,
        field_cols["needed_qty"]: 10,
        field_cols["stock"]: 10,
        field_cols["shipped_qty"]: 12,
        field_cols["etd"]: 10,
        field_cols["eta"]: 10,
        field_cols["tracking"]: 18,
        field_cols["remark"]: 20,
    }
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    return field_cols


def ensure_trim_fields(ws, banner_row, label_row, trim_col, field_cols):
    """Make sure every one of our 7 trim fields has a real column,
    inserting any that are missing (e.g. Qty Needed / Stock on a file
    that already has Item/Tracking/Shipped Qty/ETD/ETA from an earlier
    template or tool run). Existing fields keep their current column at
    this point - reorder_trim_fields (called separately, after this)
    puts everything in the canonical order; a missing field is appended
    right after the current right-most known field purely so there is
    somewhere to put it before that reorder happens. `label_row` is used
    here only to size the newly-inserted columns' width (the caller
    writes the actual label text there afterward, via
    write_trim_banner_label). The
    banner directly above (e.g. "TRIM SCHEDULE") is widened to cover
    the full, final 7-column grid, since its original width may only
    have covered the fields that already existed before any were
    appended. Returns the completed field_cols (all 7 present)."""
    field_cols = dict(field_cols)
    thin = Side(style='thin', color='000000')

    for field in TRIM_FIELD_ORDER:
        if field in field_cols:
            continue
        insert_at = max(field_cols.values()) + 1
        safe_insert_cols(ws, insert_at, 1)
        for k in list(field_cols.keys()):
            if field_cols[k] >= insert_at:
                field_cols[k] += 1
        field_cols[field] = insert_at
        ws.column_dimensions[get_column_letter(insert_at)].width = 20 if field == "remark" else 12

    grid_cols = sorted(field_cols.values())
    first_col, last_col = grid_cols[0], grid_cols[-1]
    bmc = find_merge_at(ws, banner_row, trim_col)
    if bmc and bmc.max_col < last_col:
        fill = copy.copy(ws.cell(row=bmc.min_row, column=bmc.min_col).fill)
        value = ws.cell(row=bmc.min_row, column=bmc.min_col).value
        font = copy.copy(ws.cell(row=bmc.min_row, column=bmc.min_col).font)
        alignment = copy.copy(ws.cell(row=bmc.min_row, column=bmc.min_col).alignment)
        ws.unmerge_cells(start_row=bmc.min_row, start_column=bmc.min_col,
                          end_row=bmc.max_row, end_column=bmc.max_col)
        ws.merge_cells(start_row=bmc.min_row, start_column=first_col,
                        end_row=bmc.max_row, end_column=last_col)
        anchor = ws.cell(row=bmc.min_row, column=first_col)
        anchor.value = value
        anchor.font = font
        anchor.alignment = alignment
        for cc in range(first_col, last_col + 1):
            cell = ws.cell(row=bmc.min_row, column=cc)
            cell.fill = fill
            left = thin if cc == first_col else None
            right = thin if cc == last_col else None
            cell.border = Border(left=left, right=right, top=thin, bottom=thin)

    return field_cols


def reorder_trim_fields(ws, field_cols, label_row):
    """Put the 7 trim field columns in the canonical order the user
    asked for (TRIM_FIELD_ORDER), regardless of what order they're
    already sitting in - a column that pre-existed under a different
    order (e.g. this tool's own earlier appended-at-the-end columns, or
    a legacy template) gets physically moved, not just left where it
    was. field_cols is always a contiguous block of 7 real columns by
    this point, so this is a pure left-to-right permutation within that
    same span: every row from `label_row` down to the sheet's last row
    (every style's data, plus the label row itself) is read at the OLD
    per-field column and rewritten at the NEW one. Any merge touching
    this column band first has to go, since a reorder can't coexist
    with cells merged across the columns being swapped - fill_style_
    trim_grid and clean_and_divide_style_blocks both already re-merge
    (or leave unmerged) whatever each row needs on their own next pass,
    so this never leaves anything to clean up afterwards. Returns the
    new field_cols (same columns, remapped to the right fields)."""
    grid_cols = sorted(field_cols.values())
    first_col, last_col = grid_cols[0], grid_cols[-1]
    target = {field: first_col + i for i, field in enumerate(TRIM_FIELD_ORDER)}
    if field_cols == target:
        return field_cols

    last_row = ws.max_row

    for mc in list(ws.merged_cells.ranges):
        if mc.max_row < label_row:
            continue
        if mc.max_col < first_col or mc.min_col > last_col:
            continue
        ws.unmerge_cells(start_row=mc.min_row, start_column=mc.min_col,
                          end_row=mc.max_row, end_column=mc.max_col)

    snapshot = {}
    for row in range(label_row, last_row + 1):
        for field, col in field_cols.items():
            c = ws.cell(row=row, column=col)
            snapshot[(row, field)] = (c.value, copy.copy(c.font), copy.copy(c.fill),
                                       copy.copy(c.border), copy.copy(c.alignment))

    for row in range(label_row, last_row + 1):
        for field, new_col in target.items():
            value, font, fill, border, alignment = snapshot[(row, field)]
            c = ws.cell(row=row, column=new_col)
            c.value = value
            c.font = font
            c.fill = fill
            c.border = border
            c.alignment = alignment

    old_widths = {field: ws.column_dimensions[get_column_letter(col)].width
                  for field, col in field_cols.items()}
    for field, new_col in target.items():
        w = old_widths.get(field)
        if w:
            ws.column_dimensions[get_column_letter(new_col)].width = w

    return target


def enumerate_style_blocks(ws, style_col):
    """Return [(style_value, start_row, end_row), ...] for every style block
    in the FR sheet, using the style_col merges to find each block's row
    span. Data is assumed to start right after the header block that sits
    on top of style_col (found dynamically, never hardcoded)."""
    header_mc = find_merge_at(ws, 2, style_col) or find_merge_at(ws, 1, style_col)
    data_start = (header_mc.max_row + 1) if header_mc else 4

    blocks = []
    r = data_start
    max_row = ws.max_row
    while r <= max_row:
        v = ws.cell(row=r, column=style_col).value
        if v is None or str(v).strip() == "":
            r += 1
            continue
        mc = find_merge_at(ws, r, style_col)
        start, end = (mc.min_row, mc.max_row) if mc else (r, r)
        blocks.append((v, start, end))
        r = end + 1
    return blocks


def set_left_section_top_align(ws, style_col, trim_col):
    """Everything from column A (Brand) through "FB/Trim Due" - every
    column left of the Bulk FB/Trim Schedule section itself - comes from
    a template where some columns' cells are vertically centered and
    others are top-aligned, which only becomes visible once a block has
    enough real content (a long style description, several FPP dates
    stacked up, ...) to actually show a gap. Force vertical='top' on
    every one of those columns, for every style block, on every run -
    horizontal alignment and wrap_text are left exactly as they were.

    "FB/Trim Due" is the column immediately left of wherever the Bulk
    FB/Trim Schedule section's own first column (the fabric-notes one)
    sits, which setup_trim_grid_fresh already treats as trim_col - 2 -
    so the boundary here is trim_col - 3, computed the same way rather
    than re-deriving it from header text."""
    boundary_col = trim_col - 3
    if boundary_col < 1:
        return
    for _, start, end in enumerate_style_blocks(ws, style_col):
        for col in range(1, boundary_col + 1):
            for r in range(start, end + 1):
                cell = ws.cell(row=r, column=col)
                al = cell.alignment
                if al.vertical == 'top':
                    continue
                cell.alignment = Alignment(
                    horizontal=al.horizontal, vertical='top',
                    wrap_text=al.wrap_text, text_rotation=al.text_rotation,
                    indent=al.indent, shrink_to_fit=al.shrink_to_fit,
                )


def clean_trailing_columns(ws, field_cols, banner_row, style_col):
    """Wipes every column past the sheet's real content - stray leftover
    border lines (and any messy old data) that have nothing to do with
    the trim grid - so the area to the right of it is genuinely clean,
    not just gridline-free - and normalizes whatever real, labeled
    section sits directly next to the trim grid (e.g. a "TRIM TEST"
    banner's own column) to a plain, fully-bordered look down every
    data row, no matter how patchy or messy it came in.

    Scans the banner row (and the row right below/above it, in case a
    neighboring section's own label sits one row off from this tool's
    own banner row) rightward from the trim grid for any text at all;
    a label found there (e.g. "TRIM TEST") protects that column and
    resets the search, so real sections are never touched - only a
    genuinely empty run (no label text for several columns running)
    marks where the sheet's real content actually ends.

    Everything from the LAST labeled column onward is handled in two
    ways:
      - Every column after it (value, border, fill) is wiped clean
        across every row, and any merged range reaching into that area
        is unmerged, for the sheet's full current width - nothing
        "real" should ever be out there.
      - Every column from the grid's own right edge up through that
        last labeled column (the neighboring section itself, e.g.
        "TRIM TEST") is normalized per style block, not wiped, since
        it's someone else's real section: a block whose rows there are
        genuinely empty (no per-item test data of its own) is shown as
        ONE clean cell merged across that style's whole row range, with
        a full border - never a per-row patchwork, and always clearly
        divided from the next style's own merged cell by a real border
        line. A block that DOES have real per-row content in that
        column keeps it as separate rows (never merged away), each one
        just given a plain, uniform thin border instead of whatever
        patchy mix of bordered/un-bordered rows column
        insertion/row-growing elsewhere on the sheet may have left
        behind - clean either way, regardless of how messy the input
        file was.
    """
    grid_cols = sorted(field_cols.values())
    last_col = grid_cols[-1]
    scan_rows = sorted({banner_row, banner_row + 1, max(1, banner_row - 1)})

    true_end = last_col
    c = last_col + 1
    blanks = 0
    max_scan = min(ws.max_column, last_col + 60)
    while c <= max_scan:
        has_text = any(
            ws.cell(row=r, column=c).value not in (None, "")
            for r in scan_rows
        )
        if has_text:
            true_end = c
            blanks = 0
        else:
            blanks += 1
            if blanks >= 3:
                break
        c += 1

    blocks = enumerate_style_blocks(ws, style_col)
    if blocks and true_end > last_col:
        thin = Side(style='thin', color='000000')
        uniform = Border(left=thin, right=thin, top=thin, bottom=thin)
        for _style_value, start, end in blocks:
            for cc in range(last_col + 1, true_end + 1):
                cells = [ws.cell(row=r, column=cc) for r in range(start, end + 1)]
                has_data = any(c.value not in (None, "") for c in cells)
                if has_data or start == end:
                    # Real per-row content here (e.g. a per-item test
                    # result) must never be merged away - each row just
                    # gets its own clean full border instead.
                    for c in cells:
                        c.border = uniform
                    continue
                # No real content anywhere in this style's rows for this
                # column - shown as ONE clean merged cell per style
                # (never per-row fragments), with a full border, so
                # consecutive styles are always clearly divided from
                # each other by a real border line, not just whitespace.
                for mc in list(ws.merged_cells.ranges):
                    if mc.min_row <= end and mc.max_row >= start \
                            and mc.min_col <= cc <= mc.max_col:
                        ws.unmerge_cells(start_row=mc.min_row, start_column=mc.min_col,
                                          end_row=mc.max_row, end_column=mc.max_col)
                ws.merge_cells(start_row=start, start_column=cc, end_row=end, end_column=cc)
                for c in cells:
                    c.border = uniform

    if true_end >= ws.max_column:
        return

    # Unmerge first - a cell inside a merged range other than its
    # top-left anchor is a read-only MergedCell, so values can only be
    # cleared safely once nothing in this band is merged any more.
    for mc in list(ws.merged_cells.ranges):
        if mc.max_col > true_end:
            ws.unmerge_cells(start_row=mc.min_row, start_column=mc.min_col,
                              end_row=mc.max_row, end_column=mc.max_col)

    no_border = Border()
    no_fill = PatternFill(fill_type=None)
    for r in range(1, ws.max_row + 1):
        for cc in range(true_end + 1, ws.max_column + 1):
            cell = ws.cell(row=r, column=cc)
            cell.value = None
            cell.border = no_border
            cell.fill = no_fill


def _merge_sparse_trim_rows(ws, field_cols, start, end):
    """For a single style block's trim-grid rows (start..end), every
    CONSECUTIVE run of rows that each have at most one of the 7 fields
    actually filled in - old hand-typed freeform text, most often, one
    line per row - is merged together into a SINGLE wide, bordered cell
    for the whole run (their text stacked with line breaks), not one
    merged cell per row: a run of 7 such rows becomes 1 merged cell, not
    7. Runs for EVERY style block (see clean_and_divide_style_blocks),
    including ones this run's Balance Sheets never touched, so legacy
    freeform notes elsewhere on the sheet get the same clean treatment.
    A row genuinely blank across every field is left exactly as it was.

    Also re-consolidates a run of several already-separate 1-row merges
    left over from an older run of this tool (back when each such row
    got its own individual merge instead of being combined) - an
    existing full-width merge is treated as one indivisible unit of
    however many rows it already spans, and adjacent sparse units (merged
    or not) are combined together the same way plain unmerged rows are."""
    grid_cols = sorted(field_cols.values())
    grid_first_col, grid_last_col = grid_cols[0], grid_cols[-1]
    thin = Side(style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = Font(name='Calibri', size=20)
    align = Alignment(horizontal='left', vertical='center', wrap_text=True)

    units = []
    rr = start
    while rr <= end:
        full_merge = None
        for mc in ws.merged_cells.ranges:
            if mc.min_row <= rr <= mc.max_row and mc.min_col <= grid_first_col and mc.max_col >= grid_last_col:
                full_merge = mc
                break
        if full_merge is not None:
            text = ws.cell(row=full_merge.min_row, column=grid_first_col).value
            text = str(text).strip() if text not in (None, "") else ""
            units.append({"start": full_merge.min_row, "end": min(full_merge.max_row, end), "text": text})
            rr = full_merge.max_row + 1
            continue

        filled = [(f, ws.cell(row=rr, column=col).value) for f, col in field_cols.items()]
        filled = [(f, v) for f, v in filled if v is not None and str(v).strip() != ""]
        if len(filled) <= 1:
            units.append({"start": rr, "end": rr, "text": str(filled[0][1]) if filled else ""})
        else:
            units.append({"start": rr, "end": rr, "text": None})  # structured row: a hard boundary
            # A genuinely structured row is otherwise left exactly as it
            # is here (its own border/value never touched). But when a
            # brand-new field column has just been appended to the grid
            # (e.g. REMARK added to a chart that already had real trim
            # data written under the old, narrower field_cols), every row
            # like this one anywhere on the sheet - not just the style
            # being processed this run - needs that new column's cell to
            # pick up the same full border as its siblings, or it would
            # sit there as a blank, borderless gap in an otherwise clean
            # bordered row. Re-applying the border to every field column
            # here is harmless for a row that already had it.
            for col in field_cols.values():
                ws.cell(row=rr, column=col).border = border
        rr += 1

    i = 0
    n = len(units)
    while i < n:
        if units[i]["text"] is None:
            i += 1
            continue
        run_start_i = i
        texts = []
        while i < n and units[i]["text"] is not None:
            if units[i]["text"]:
                texts.append(units[i]["text"])
            i += 1
        rr_start = units[run_start_i]["start"]
        rr_end = units[i - 1]["end"]
        if not texts:
            continue  # the whole run is genuinely blank - leave it untouched

        for other in list(ws.merged_cells.ranges):
            if other.min_row <= rr_end and other.max_row >= rr_start \
                    and other.min_col <= grid_last_col and other.max_col >= grid_first_col:
                ws.unmerge_cells(start_row=other.min_row, start_column=other.min_col,
                                  end_row=other.max_row, end_column=other.max_col)
        ws.merge_cells(start_row=rr_start, start_column=grid_first_col, end_row=rr_end, end_column=grid_last_col)
        for col in range(grid_first_col, grid_last_col + 1):
            for rr2 in range(rr_start, rr_end + 1):
                ws.cell(row=rr2, column=col).border = border
        c = ws.cell(row=rr_start, column=grid_first_col)
        c.value = "\n".join(texts)
        c.font = font
        c.alignment = align
        for rr2 in range(rr_start, rr_end + 1):
            ws.row_dimensions[rr2].height = max(ws.row_dimensions[rr2].height or 0, 50)


def clean_and_divide_style_blocks(ws, style_col, field_cols):
    """Runs on every process() call (including re-runs on an already
    once-expanded file, so it also retroactively cleans up a live file the
    user re-uploads), after all Balance Sheets for this run have been
    filled in. For every style block in the sheet:
      - Any BLANK cell to the right of this tool's own TRIM grid (two
        columns past the grid's last field, to leave the "Trim Test"-style
        column alone - derived from the grid's own columns, never a
        hardcoded column letter, since that area's width varies by file)
        has its border cleared and a plain white fill applied, so Excel's
        default gridlines stop showing through it.
      - Every row in the sheet's data range has its row-level default
        border cleared too (Excel renders this across the WHOLE row out
        to its last column when someone selects entire rows and applies a
        border, independent of any actual cell - invisible to, and
        unreachable by, per-cell iteration no matter how far right it
        scans). Any cell with its own explicit style - everything real
        data or this tool ever wrote - keeps that style regardless, since
        a cell's own style always overrides the row default.
      - A style block whose Trim grid is still a single, untouched
        one-column merge (i.e. this tool hasn't filled it from a Balance
        Sheet) has that merge widened across the full grid width and its
        borders cleared too, so it renders as one clean blank cell instead
        of a messy leftover grid.
      - A style block that HAS been filled runs the same "merge any row
        with at most one field filled into one wide bordered cell" pass
        fill_style_trim_grid itself applies - but here it runs for EVERY
        style block on the sheet, not only the ones this particular run's
        Balance Sheets happened to touch. That is what cleans up a style
        whose trim data is old hand-typed freeform text left over from
        before this tool ever processed it, sitting untouched in one
        column with the rest of that row blank.
      - Every block, filled or not, gets a permanent vertical divider line
        right after its own grid, on every row - plus a bottom-border
        divider at its last row spanning from the grid's first column to
        the sheet's last column, so consecutive styles stay easy to tell
        apart.
    """
    no_side = Side(style=None)
    no_border = Border(left=no_side, right=no_side, top=no_side, bottom=no_side)
    thin = Side(style='thin', color='000000')
    white_fill = PatternFill(fill_type="solid", start_color="FFFFFFFF", end_color="FFFFFFFF")

    grid_cols = sorted(field_cols.values())
    trim_col = grid_cols[0]
    grid_last_col = grid_cols[-1]
    outer_start = grid_last_col + 2   # +1 = whatever followed TRIM originally (left alone), +2 = beyond that
    last_col = ws.max_column

    blocks = enumerate_style_blocks(ws, style_col)

    if blocks:
        data_start = blocks[0][1]
        data_end = ws.max_row

        no_row_border = Border(left=no_side, right=no_side, top=no_side, bottom=no_side)
        for rr in range(data_start, data_end + 1):
            ws.row_dimensions[rr].border = no_row_border

        # Qty Needed / Stock / Shipped Qty are plain counts, never dates -
        # but a cell can inherit a leftover date number format from
        # whatever used to sit there (often copied from the adjacent
        # ETD/ETA columns), which then displays a perfectly normal
        # quantity as a garbled date. Forcing these three columns back to
        # "General" here runs for every style block on every pass
        # (including ones this run's own Balance Sheets never touched),
        # so it cleans up old leftover formatting everywhere on the
        # sheet, not just what gets freshly written this run.
        qty_cols = [field_cols[f] for f in ("needed_qty", "stock", "shipped_qty") if f in field_cols]
        if qty_cols:
            for rr in range(data_start, data_end + 1):
                for cc in qty_cols:
                    ws.cell(row=rr, column=cc).number_format = "General"

        if outer_start <= last_col:
            for rr in range(data_start, data_end + 1):
                for cc in range(outer_start, last_col + 1):
                    cell = ws.cell(row=rr, column=cc)
                    if cell.value is None or str(cell.value).strip() == "":
                        cell.border = no_border
                        cell.fill = white_fill

    for style_value, start, end in blocks:
        mc = find_merge_at(ws, start, trim_col)
        untouched = mc is not None and mc.min_row == start and mc.max_row == end \
            and mc.min_col == trim_col and mc.max_col == trim_col

        if untouched:
            ws.unmerge_cells(start_row=mc.min_row, start_column=mc.min_col,
                              end_row=mc.max_row, end_column=mc.max_col)
            # Any other merge overlapping the target rectangle must be
            # removed first - openpyxl does not check for overlaps, so
            # merging over one would silently create two overlapping
            # merged ranges and corrupt the file.
            for other in list(ws.merged_cells.ranges):
                if other.max_row < start or other.min_row > end \
                        or other.max_col < trim_col or other.min_col > grid_last_col:
                    continue
                ws.unmerge_cells(start_row=other.min_row, start_column=other.min_col,
                                  end_row=other.max_row, end_column=other.max_col)
            ws.merge_cells(start_row=start, start_column=trim_col, end_row=end, end_column=grid_last_col)
            for rr in range(start, end + 1):
                for cc in range(trim_col, grid_last_col + 1):
                    ws.cell(row=rr, column=cc).border = no_border
        else:
            _merge_sparse_trim_rows(ws, field_cols, start, end)

        # Permanent divider right after our own grid, on every row of the
        # block (independent of whatever the original file's own
        # formatting was there).
        for rr in range(start, end + 1):
            cell = ws.cell(row=rr, column=grid_last_col)
            b = cell.border
            cell.border = Border(left=b.left, top=b.top, bottom=b.bottom, right=thin)

        # style-boundary divider, across the grid + whatever is further right
        for cc in range(trim_col, last_col + 1):
            cell = ws.cell(row=end, column=cc)
            existing = cell.border
            cell.border = Border(left=existing.left, right=existing.right,
                                  top=existing.top, bottom=thin)


def _extend_fresh_single_row_block(ws, block_start_row, new_end_row, grid_first_col):
    """A style row that was exactly one row tall (no merge at all on any
    of its own columns) just had blank rows inserted below it to fit the
    trim grid. Every column to the left of the trim grid (style no,
    description, sketch, in-charge, fit status, ...) should read as one
    unified block spanning the style's full new height, the same way an
    already multi-row style block elsewhere on this sheet does - so merge
    each of those columns from block_start_row to new_end_row, carrying
    the original single row's fill down the merge and drawing a plain
    thin box around it (thin top only at block_start_row, thin bottom
    only at new_end_row, thin left/right the whole way down) - the same
    border shape every other real multi-row style block already uses."""
    if new_end_row <= block_start_row:
        return
    thin = Side(style='thin', color='000000')
    for col in range(1, grid_first_col):
        if find_merge_at(ws, block_start_row, col):
            continue  # already its own merge (shouldn't happen here, but don't clobber it)
        fill = copy.copy(ws.cell(row=block_start_row, column=col).fill)
        ws.merge_cells(start_row=block_start_row, start_column=col, end_row=new_end_row, end_column=col)
        for rr in range(block_start_row, new_end_row + 1):
            cell = ws.cell(row=rr, column=col)
            cell.fill = fill
            cell.border = Border(
                left=thin, right=thin,
                top=thin if rr == block_start_row else None,
                bottom=thin if rr == new_end_row else None,
            )


def fill_style_trim_grid(ws, style_col, field_cols, style_number, rows_out, preserve_existing=False, prior_structured_count=0, prior_freeform_count=0, label_row=None, buy_month=None):
    """Find the row block for `style_number` (freshly, since row positions
    may have shifted from earlier styles being grown) and write rows_out
    (a list of field->value dicts) into a bordered grid there, writing
    each field into its own mapped column (field_cols), growing the block
    if needed. Returns a dict with what happened, or None if the style
    wasn't found.

    Every field except "remark" is always fully replaced with this run's
    rows_out - garment quantities and the like do change between Balance
    Sheet updates, so nothing here is ever left stale (preserve_existing/
    prior_structured_count/prior_freeform_count below are now always
    called with their default, inert values - see process() - and kept
    only so an older caller signature still works). "remark" is the one
    exception: see the note right above where it is written, further down
    in this function - it only ever gains text, never loses it.

    `buy_month`: a normalized "Oct buy" / "Nov buy" / ... string (from
    detect_buy_month on this style's own Balance Sheet), or None. Tagged
    onto the style's first row's REMARK only (not every line), so one FR
    chart that combines several months' buys still shows, per style,
    which month it belongs to - without repeating that tag on every trim
    line.

    `preserve_existing`: when True, whatever is already sitting in the
    field_cols columns for this block (e.g. hand-typed trim notes from
    before this tool ever touched this style) is captured first:
    structured rows to the TOP, a freeform note to the BOTTOM (merged),
    instead of being deleted. When False (the normal case once this
    tool has already claimed the style), only this run's NEW-DATA rows
    are replaced, so repeated re-runs don't stack up forever - but
    `prior_structured_count` / `prior_freeform_count`, if given, still
    carry forward those rows from their own correct ends of the block,
    so neither is ever lost on a later, non-first run.

    `label_row`: the dedicated trim-field-label row written by
    write_trim_banner_label. Only the style block that starts right
    under the header (its own start_row at or above label_row) is ever
    affected - the grid for that one style is clamped to begin at
    label_row + 1 so it never overwrites the label row itself; every
    later style block further down the sheet already starts well below
    label_row and is untouched by this."""
    target_row = None
    want_key = _style_number_key(style_number)
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=style_col).value
        if _style_value_matches(v, style_number, want_key):
            target_row = r
            break
        # A block can also be a deliberately MERGED one a person built by
        # hand to cover more than one real style at once (e.g. an
        # Asia-fit base style and its Global-fit "A" variant combined
        # into one row, written as "1188870/1188870A") - split it apart
        # and match each piece the same way, so either style's own
        # Balance Sheet finds this same shared block (see
        # _style_cell_tokens).
        if v is not None and ("/" in str(v) or "\n" in str(v)):
            if any(_style_value_matches(tok, style_number, want_key) for tok in _style_cell_tokens(v)):
                target_row = r
                break
    if target_row is None:
        return None

    # The style's true row span always comes from the STYLE column's own
    # merge, never from the TRIM columns' - their merge state varies (a
    # single untouched column, a widened-but-empty grid left by the
    # cleanup pass, or no merge at all once this tool has already written
    # real data there on an earlier run), so it can't be trusted to
    # reflect the block's actual height, especially when re-processing a
    # style that was already filled before.
    style_mc = find_merge_at(ws, target_row, style_col)
    if style_mc:
        start_row, end_row = style_mc.min_row, style_mc.max_row
    else:
        start_row = end_row = target_row

    # block_start_row keeps the STYLE column's own true, unclamped block
    # start - this is what grow_block_insert_rows must be given below so
    # it can find and widen the OTHER (non-trim) columns' own merges for
    # this block, which still start there. start_row itself may get
    # pulled down past label_row right after this (for the trim grid's
    # own writing only) - using the clamped value instead here would
    # make every other column's merge silently stop matching and never
    # grow with the block.
    block_start_row = start_row

    if label_row is not None and start_row <= label_row:
        start_row = label_row + 1

    # Pre-existing content here isn't always 7 separate per-field values
    # - it can be a single note merged across several rows AND several
    # of our field columns at once (one freeform comment, not
    # structured data), or it can be genuine structured trim data
    # someone already imported another way (several distinct field
    # values per row). The two are kept apart from the moment they're
    # found: structured rows go to the TOP of the grid (real item data,
    # exactly where it originally was), freeform ones to the BOTTOM,
    # merged into one wide cell (out of the way until a real Balance
    # Sheet update for that item comes in).
    structured_preserved = []
    freeform_preserved = []

    def _classify_and_add(vals):
        filled = [f for f, v in vals.items() if v is not None and str(v).strip() != ""]
        (freeform_preserved if len(filled) <= 1 else structured_preserved).append(vals)

    if preserve_existing:
        # Reading each field "merge-aware" would otherwise repeat a wide
        # merged note's text into every field column it happens to
        # cover; only the first field column that hits a given merge
        # keeps its text, the rest stay blank for that row - and once a
        # multi-row merge is captured, skip straight past the rows it
        # already covers instead of re-capturing them as blank duplicates.
        rr = start_row
        while rr <= end_row:
            vals = {}
            any_val = False
            seen_merges = set()
            next_row = rr + 1
            for field, col in field_cols.items():
                mc = find_merge_at(ws, rr, col)
                if mc:
                    key = (mc.min_row, mc.min_col, mc.max_row, mc.max_col)
                    v = None if key in seen_merges else ws.cell(row=mc.min_row, column=mc.min_col).value
                    seen_merges.add(key)
                    next_row = max(next_row, mc.max_row + 1)
                else:
                    v = ws.cell(row=rr, column=col).value
                if v is not None and str(v).strip() != "":
                    any_val = True
                vals[field] = v
            if any_val:
                _classify_and_add(vals)
            rr = next_row
    elif prior_structured_count > 0 or prior_freeform_count > 0:
        # Not this style's first run, but an earlier run already moved
        # some pre-existing content into place: structured rows at the
        # very TOP of the block, a freeform note at the very BOTTOM -
        # exactly where every run (including this one) puts them. That
        # content must keep being carried forward on every later run
        # too, not just captured once and then left for this run's new
        # data and clearing pass to overwrite - so read each group back
        # from its own correct end of the block (as it stands right
        # now), not as one combined guess at "the trailing N rows".
        for rr in range(start_row, start_row + prior_structured_count):
            structured_preserved.append({field: ws.cell(row=rr, column=col).value
                                          for field, col in field_cols.items()})
        for rr in range(end_row - prior_freeform_count + 1, end_row + 1):
            freeform_preserved.append({field: ws.cell(row=rr, column=col).value
                                        for field, col in field_cols.items()})

    preserved_rows = structured_preserved + freeform_preserved
    n_needed = len(rows_out)
    total_needed = n_needed + len(preserved_rows)
    available = end_row - start_row + 1
    added_rows = 0

    grid_cols = sorted(field_cols.values())
    grid_first_col, grid_last_col = grid_cols[0], grid_cols[-1]

    if total_needed > available:
        shortfall = total_needed - available
        old_block_end = end_row
        grow_block_insert_rows(ws, block_start_row, end_row, shortfall)
        end_row += shortfall
        added_rows = shortfall
        # A style that was still a single, never-merged row (never grown
        # before, and no colorway sub-rows splitting it) has nothing for
        # grow_block_insert_rows to widen - every other column (style no,
        # description, sketch, ...) is left as one real row sitting above
        # a stack of brand-new blank ones, instead of growing to match the
        # trim grid like an already-multi-row style block does. Only a
        # block that was exactly 1 row before this growth qualifies - a
        # block already spanning several rows (e.g. real per-colorway
        # sub-rows) is left alone, since inferring which of its columns
        # should merge together and which should stay split per line
        # cannot be done safely from here.
        if block_start_row == old_block_end:
            _extend_fresh_single_row_block(ws, block_start_row, end_row, grid_first_col)

    # REMARK is never simply overwritten like the other 7 fields (item
    # through AWB#, which always get fully replaced with this run's fresh
    # Balance Sheet data - garment quantities etc. do change between runs,
    # so nothing stale should ever linger there). A REMARK cell can hold a
    # hand-typed note that predates this run, or a note this tool itself
    # wrote on an earlier run (a per-item note pulled from an earlier
    # Balance Sheet, or a previously-added buy-month tag) - captured here,
    # by row offset from the block's own top, BEFORE anything below clears
    # or rewrites the grid, so it can be carried forward (never deleted,
    # only added to - see append_remark_text) once the new rows are written.
    remark_col = field_cols.get("remark")
    prior_remarks = {}
    if remark_col is not None:
        for rr in range(start_row, end_row + 1):
            v = ws.cell(row=rr, column=remark_col).value
            if v is not None and str(v).strip() != "":
                prior_remarks[rr - start_row] = str(v)

    # Clear out whatever currently occupies the trim grid columns for this
    # block: unmerge anything overlapping that area (an untouched single
    # column, or an already-widened empty grid from the cleanup pass).
    # Values were already captured above (preserved_rows), so this is
    # safe even when preserving - only the merge geometry is touched.
    for other in list(ws.merged_cells.ranges):
        if other.max_row < start_row or other.min_row > end_row \
                or other.max_col < grid_first_col or other.min_col > grid_last_col:
            continue
        ws.unmerge_cells(start_row=other.min_row, start_column=other.min_col,
                          end_row=other.max_row, end_column=other.max_col)

    thin = Side(style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = Font(name='Calibri', size=20)
    align = Alignment(horizontal='left', vertical='center', wrap_text=True)

    # structured_preserved/freeform_preserved were already classified
    # above (either from a fresh first-run capture or carried forward
    # from their own correct ends of the block) - structured goes back
    # to the TOP (real item data, exactly where it originally was,
    # ahead of this run's freshly extracted rows), freeform stays at
    # the BOTTOM, merged into one wide cell.
    tagged_rows = ([("structured", v) for v in structured_preserved]
                   + [("new", v) for v in rows_out]
                   + [("freeform", v) for v in freeform_preserved])

    # Whenever a row - whatever it is (a carried-forward freeform note,
    # or just as often a plain NEW row straight out of the Balance Sheet
    # whose own "item" cell already held one big hand-typed paragraph
    # instead of real per-field values) - ends up with at most one field
    # actually filled in, it does not get its own separate 1-row merge:
    # the WHOLE run of consecutive such rows is merged together into ONE
    # wide cell (their text stacked with line breaks), exactly as that
    # text originally sat in a single cell before. A run of 7 such rows
    # becomes 1 merged cell, not 7; an isolated single one still becomes
    # its own (1-row) merged cell the same way. A row with more than one
    # field filled always breaks the run and keeps its normal per-field
    # columns.
    i = 0
    n = len(tagged_rows)
    while i < n:
        _, vals = tagged_rows[i]
        filled = [f for f, v in vals.items() if f != "fills" and v is not None and str(v).strip() != ""]
        if len(filled) <= 1:
            run_start_i = i
            texts = []
            while i < n:
                _, rvals = tagged_rows[i]
                rfilled = [f for f, v in rvals.items() if f != "fills" and v is not None and str(v).strip() != ""]
                if len(rfilled) > 1:
                    break
                if rfilled:
                    texts.append(str(rvals[rfilled[0]]))
                i += 1
            rr_start = start_row + run_start_i
            rr_end = start_row + (i - 1)
            for other in list(ws.merged_cells.ranges):
                if other.min_row <= rr_end and other.max_row >= rr_start \
                        and other.min_col <= grid_last_col and other.max_col >= grid_first_col:
                    ws.unmerge_cells(start_row=other.min_row, start_column=other.min_col,
                                      end_row=other.max_row, end_column=other.max_col)
            ws.merge_cells(start_row=rr_start, start_column=grid_first_col, end_row=rr_end, end_column=grid_last_col)
            # A merged range's visible outline comes from EVERY cell it
            # spans, not just the anchor - leaving the others at their
            # prior (often blank/no-border) style would show as a
            # top/bottom line only over the anchor's own width, with a
            # gap for the rest of the merged box.
            for col in range(grid_first_col, grid_last_col + 1):
                for rr in range(rr_start, rr_end + 1):
                    ws.cell(row=rr, column=col).border = border
            c = ws.cell(row=rr_start, column=grid_first_col)
            c.value = "\n".join(texts)
            c.font = font
            c.alignment = align
            for rr in range(rr_start, rr_end + 1):
                ws.row_dimensions[rr].height = 50
        else:
            rr = start_row + i
            # A row freshly extracted from the Balance Sheet carries its
            # own "fills" dict (field -> RGB hex or None), captured
            # alongside its value by extract_trim_rows - whatever genuine
            # highlight (gray, yellow, ...) that field's source cell had
            # there is carried over onto this FR cell unchanged. A
            # preserved/legacy row has no such dict, so every one of its
            # fields is left with no fill. Either way the fill is always
            # set explicitly (never skipped), so a cell that lost its
            # highlight on a later Balance Sheet update doesn't keep
            # showing a stale color from an earlier run.
            fills = vals.get("fills") or {}
            row_offset = rr - start_row
            for field, col in field_cols.items():
                c = ws.cell(row=rr, column=col)
                if field == "remark":
                    # Never a plain overwrite like the other 7 fields: carry
                    # forward whatever was already in this row's REMARK
                    # (captured above, before anything was touched) and only
                    # ADD this run's own text to it (see append_remark_text)
                    # - a hand-typed note, or an earlier run's own note,
                    # never gets silently erased by a later Balance Sheet
                    # update. The buy-month tag (if this style's Balance
                    # Sheet had one) is attached once, to the style's very
                    # first row only, so it reads as one clear tag per style
                    # instead of repeating on every trim line.
                    combined = append_remark_text(prior_remarks.get(row_offset, ""), vals.get("remark") or "")
                    if row_offset == 0 and buy_month:
                        combined = append_remark_text(combined, buy_month)
                    c.value = combined
                else:
                    c.value = vals.get(field, "")
                c.border = border
                c.font = font
                if field == "remark" and c.value and "\n" in str(c.value):
                    # A multi-line numbered REMARK (preserved note(s) + a
                    # buy-month tag) reads top-to-bottom like the numbered
                    # list it is - centering it vertically like every other,
                    # normally one-line field would crowd/clip the first and
                    # last lines against the row's own borders instead.
                    c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
                else:
                    c.alignment = align
                if field in ("needed_qty", "stock", "shipped_qty"):
                    # Plain counts, never dates - without this a cell can
                    # inherit a leftover date format (often copied from
                    # the adjacent ETD/ETA columns) and show a normal
                    # quantity as a garbled date.
                    c.number_format = "General"
                highlight = fills.get(field)
                if highlight:
                    c.fill = PatternFill(fill_type="solid", start_color=highlight, end_color=highlight)
                else:
                    c.fill = PatternFill(fill_type=None)
            row_height = 50
            remark_value = ws.cell(row=rr, column=remark_col).value if remark_col is not None else None
            if remark_value and "\n" in str(remark_value):
                # Generously sized (and top-aligned above) for this chart's
                # 20pt font with mixed Korean/English text, rather than a
                # tight guess - a little extra blank space below the text
                # reads far better than a clipped last line.
                row_height = max(row_height, 46 * (str(remark_value).count("\n") + 1) + 25)
            ws.row_dimensions[rr].height = row_height
            i += 1

    # Clear any leftover rows below the newly written data within this
    # block (e.g. an earlier run left more trim lines than this run needs).
    no_side = Side(style=None)
    no_border = Border(left=no_side, right=no_side, top=no_side, bottom=no_side)
    no_fill = PatternFill(fill_type=None)
    for rr in range(start_row + total_needed, end_row + 1):
        for col in field_cols.values():
            cell = ws.cell(row=rr, column=col)
            cell.value = None
            cell.border = no_border
            cell.fill = no_fill

    return dict(target_row=start_row, rows_written=n_needed, rows_preserved=len(preserved_rows),
                rows_structured_preserved=len(structured_preserved),
                rows_freeform_preserved=len(freeform_preserved),
                rows_added=added_rows, block_start=start_row, block_end=end_row)


META_SHEET_NAME = "_frtrim_meta"


def get_or_create_meta_sheet(wb):
    """A hidden helper sheet used only to remember which style numbers
    this tool has already claimed (i.e. already written its own clean
    bordered grid for) in this FR workbook - never meant to be seen or
    edited by the user. Column A holds one claimed style number per
    row; column B holds how many genuine structured legacy rows (kept
    at the TOP of the grid, one field per column) were captured the
    first time this style was claimed, column C how many freeform
    single-note rows (kept at the BOTTOM, merged into one wide cell)
    were. This is what tells a style's very first run (where any
    pre-existing hand-typed trim content must be captured and
    preserved, not deleted) apart from a routine re-run (where this
    tool's own previous NEW-data rows are simply replaced with the
    latest Balance Sheet numbers - but both of those preserved groups
    must keep being carried forward, from their own correct ends of
    the block, on every run from here on, never just the first, or
    they would be silently overwritten the very next time this tool
    runs)."""
    if META_SHEET_NAME in wb.sheetnames:
        return wb[META_SHEET_NAME]
    meta = wb.create_sheet(META_SHEET_NAME)
    try:
        meta.sheet_state = "veryHidden"
    except Exception:
        meta.sheet_state = "hidden"
    return meta


def is_style_claimed(meta_ws, style_number):
    key = str(style_number).strip()
    for row in meta_ws.iter_rows(min_col=1, max_col=1):
        v = row[0].value
        if v is not None and str(v).strip() == key:
            return True
    return False


def get_claimed_preserved_counts(meta_ws, style_number):
    """Returns (structured_count, freeform_count): how many rows at the
    TOP of this style's grid are carried-forward structured legacy data,
    and how many at the BOTTOM are a carried-forward freeform note.
    (0, 0) if the style was never claimed, or had nothing to preserve."""
    key = str(style_number).strip()
    for row in meta_ws.iter_rows(min_col=1, max_col=3):
        v = row[0].value
        if v is not None and str(v).strip() == key:
            b = row[1].value if len(row) > 1 else None
            c = row[2].value if len(row) > 2 else None
            return (int(b) if isinstance(b, (int, float)) else 0,
                    int(c) if isinstance(c, (int, float)) else 0)
    return (0, 0)


def mark_style_claimed(meta_ws, style_number, structured_count=0, freeform_count=0):
    key = str(style_number).strip()
    for row in meta_ws.iter_rows(min_col=1, max_col=3):
        v = row[0].value
        if v is not None and str(v).strip() == key:
            ws = row[0].parent
            ws.cell(row=row[0].row, column=2, value=structured_count)
            ws.cell(row=row[0].row, column=3, value=freeform_count)
            return
    r = 1
    while meta_ws.cell(row=r, column=1).value is not None:
        r += 1
    meta_ws.cell(row=r, column=1, value=key)
    meta_ws.cell(row=r, column=2, value=structured_count)
    meta_ws.cell(row=r, column=3, value=freeform_count)


def _fr_layout_meta_key(sheet_name):
    return f"__layout__:{sheet_name}"


def save_fr_layout_to_meta(meta_ws, sheet_name, field_cols):
    """Persists the FR trim-grid's field_cols mapping (which real column
    holds each of the 7 fields) for this exact sheet name, so a later
    re-scan of the same file (find_fr_layout) can recover it even when
    there is no more per-column label text anywhere on the sheet to scan
    for - the 7 labels now live only inside the banner cell itself. Keyed
    by sheet name in the same column A that style numbers use (via a
    "__layout__:" prefix no real style number can ever match), with the
    mapping itself JSON-encoded into column B so it never collides with
    the per-style structured/freeform counts other rows keep there."""
    key = _fr_layout_meta_key(sheet_name)
    payload = json.dumps(field_cols)
    for row in meta_ws.iter_rows(min_col=1, max_col=1):
        v = row[0].value
        if v is not None and str(v).strip() == key:
            meta_ws.cell(row=row[0].row, column=2, value=payload)
            return
    r = 1
    while meta_ws.cell(row=r, column=1).value is not None:
        r += 1
    meta_ws.cell(row=r, column=1, value=key)
    meta_ws.cell(row=r, column=2, value=payload)


def load_fr_layout_from_meta(meta_ws, sheet_name):
    """Returns the field_cols dict saved by save_fr_layout_to_meta for
    this sheet name, or {} if nothing has ever been saved for it (a
    genuinely first-time file)."""
    key = _fr_layout_meta_key(sheet_name)
    for row in meta_ws.iter_rows(min_col=1, max_col=2):
        v = row[0].value
        if v is not None and str(v).strip() == key:
            raw = row[1].value if len(row) > 1 else None
            if not raw:
                return {}
            try:
                data = json.loads(raw)
            except (TypeError, ValueError):
                return {}
            return {k: int(v2) for k, v2 in data.items()}
    return {}


# ---------------------------------------------------------------------------
# floating image (plain embedded picture, NOT "Picture in Cell") position
# preservation
# ---------------------------------------------------------------------------
# A plain picture (Excel Insert > Pictures, anchored to a cell range - by far
# the most common way a SKETCH/style photo ends up on these charts) survives
# an openpyxl load/save round trip on its own. What it does NOT survive is
# ws.insert_rows/insert_cols: unlike merges and formulas (fixed above by
# grow_block_insert_rows/insert_blank_row/safe_insert_cols), openpyxl never
# touches a picture's anchor when rows or columns are inserted, so every time
# a style's block grows, every picture at or below that point is silently
# left pinned to its old absolute row while the real content around it moves
# down - a few runs of growth later it ends up floating over the wrong
# style, or (if enough rows have ever been removed/consolidated anywhere on
# the sheet, which this tool never does but a manual Excel edit can) parked
# far below all real content where it is effectively invisible. That is
# exactly what gets reported as a photo "disappearing".
#
# Fixed the same way the rich-value pictures below are: capture which
# style's block each picture sits in (and how far down from that block's own
# top) before anything on the sheet changes, then re-anchor it at that same
# offset from that style's block position afterwards - so every picture
# tracks its own style, regardless of how much growth happened anywhere on
# the sheet this run.


def capture_floating_image_positions(ws, style_col):
    """Returns a list of {"image": <openpyxl image>, "style": value|None,
    "row_offset": int|None, "height": int|None} - one per picture in
    ws._images that has a cell-based anchor. `style` is the style number
    whose block (per enumerate_style_blocks, read fresh right now, before
    this run changes anything) contains the picture's current anchor row;
    None if the picture does not fall inside any style block at all - most
    often a stray leftover from rows that were removed/consolidated at some
    point without its picture being moved along. restore_floating_image_
    positions below gives those a safe, visible home instead of leaving
    them wherever they happen to be."""
    images = getattr(ws, "_images", None)
    if not images:
        return []
    blocks = enumerate_style_blocks(ws, style_col)
    captured = []
    for img in images:
        anchor = getattr(img, "anchor", None)
        frm = getattr(anchor, "_from", None) if anchor is not None else None
        if frm is None or frm.row is None:
            continue
        excel_row = frm.row + 1  # anchor rows are 0-indexed
        owner = None
        offset = None
        for style_value, start, end in blocks:
            if start <= excel_row <= end:
                owner = style_value
                offset = excel_row - start
                break
        to = getattr(anchor, "to", None)
        height = (to.row - frm.row) if (to is not None and to.row is not None) else None
        captured.append({"image": img, "style": owner, "row_offset": offset, "height": height})
    return captured


def restore_floating_image_positions(ws, style_col, captured, log=None, styles_with_other_image=None):
    """Re-anchors every picture capture_floating_image_positions found, at
    the same row-offset from its owning style's block as before, using that
    style's block position NOW (after all of this run's growth/rewrites) -
    so a picture always stays with its own style instead of staying pinned
    to an absolute row. A picture whose style can no longer be found (or
    that was never inside any block to begin with) is given to the LAST
    style block on the sheet that does not already have a picture of its
    own, scanning backwards - `styles_with_other_image` (style numbers
    already covered by a "Picture in Cell" rich-value photo - see
    extract_richvalue_image_cells/resolve_image_style_owners - a second,
    completely separate way a style can already have its own SKETCH photo
    that this function has no other way of seeing) is treated as already
    having one too, so an orphan is never dropped onto a style that
    already has a photo through that other mechanism. A style with
    neither kind of picture yet is used instead; if every style already
    has one, the orphan is left exactly where it was and noted in `log`
    (if given), so nothing is ever silently lost without the user finding
    out."""
    if not captured:
        return
    blocks = enumerate_style_blocks(ws, style_col)
    block_by_style = {}
    for style_value, start, end in blocks:
        block_by_style.setdefault(style_value, start)

    def place(item, new_start):
        anchor = getattr(item["image"], "anchor", None)
        frm = getattr(anchor, "_from", None) if anchor is not None else None
        to = getattr(anchor, "to", None) if anchor is not None else None
        if frm is None:
            return
        offset = item["row_offset"] if item["row_offset"] is not None else 0
        new_from_row = new_start - 1 + offset
        frm.row = new_from_row
        if to is not None:
            height = item["height"] if item["height"] is not None else 6
            to.row = new_from_row + height

    has_image = set(styles_with_other_image or [])
    unresolved = []
    for item in captured:
        style = item["style"]
        if style is not None and style in block_by_style:
            place(item, block_by_style[style])
            has_image.add(style)
        else:
            unresolved.append(item)

    if unresolved and blocks:
        candidates = [(sv, start) for sv, start, _ in reversed(blocks) if sv not in has_image]
        for item in unresolved:
            if candidates:
                target_style, target_start = candidates.pop(0)
                place(item, target_start)
                has_image.add(target_style)
                if log is not None:
                    log.append(
                        f"연결된 스타일을 찾지 못한 사진 1개를 스타일({target_style})의 "
                        f"SKETCH 위치로 옮겼습니다 - 다른 스타일 사진이면 알려주세요."
                    )
            elif log is not None:
                log.append("연결된 스타일을 찾지 못한 사진이 있어 원래 위치를 그대로 두었습니다 - 확인해주세요.")


# ---------------------------------------------------------------------------
# Excel "Picture in Cell" (rich-value) image preservation
# ---------------------------------------------------------------------------
# Recent Excel's "Insert Picture > Place in Cell" feature (used e.g. for a
# SKETCH column showing a style's swatch photo right in the grid) stores the
# picture as a rich-value object, referenced from the cell only via a `vm="N"`
# attribute - openpyxl has no support for this at all, and silently drops
# every such picture (plus the handful of workbook-level XML parts backing
# it) the moment a workbook is loaded and saved through it. The cell's own
# cached fallback value (what a non-rich-value-aware reader shows in place of
# the picture, normally the literal text "#VALUE!") round-trips fine since
# that part IS plain cell data - which is exactly why this used to look like
# a pre-existing broken formula rather than an image this tool was dropping.
#
# These three functions restore them: capture which cells had one and which
# style owned that row (before this tool moves anything), run the normal
# openpyxl-based process() as usual, then graft the untouched image parts
# from the ORIGINAL file's raw zip onto the processed file's raw zip, at
# each owning style's new row - entirely outside openpyxl, which cannot
# write any of this either. A file with no such pictures costs nothing extra
# (extract_richvalue_image_cells returns [] immediately), so this is always
# safe to run.

_XML_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_DOC_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _richvalue_sheet_target(zf, sheet_name):
    """Resolves a sheet name to its worksheet part path (e.g.
    "xl/worksheets/sheet1.xml") inside an open zipfile.ZipFile, via
    workbook.xml + workbook.xml.rels - never assumed from sheet order,
    since that can differ between the original and processed files."""
    wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for sh in wb_xml.iter(f"{_XML_NS}sheet"):
        if sh.get("name") == sheet_name:
            rid = sh.get(f"{_REL_DOC_NS}id")
            break
    if rid is None:
        return None
    rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for rel in rels_xml.iter(f"{_PKG_REL_NS}Relationship"):
        if rel.get("Id") == rid:
            target = (rel.get("Target") or "").lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            return target
    return None


def extract_richvalue_image_cells(xlsx_bytes, sheet_name):
    """Scans the RAW zip of an .xlsx (bytes) for cells using Excel's
    'Picture in Cell' rich-value feature (a `vm="N"` attribute) on the
    given sheet. Returns [] immediately if the file has no such feature
    at all (the normal case), or a list of
    {"row": int, "col": "D", "vm": int, "t": str|None, "v": str|None}
    for each one found - t/v are that cell's own cached fallback
    type/value (normally t="e", v="#VALUE!"), carried along so the
    exact same fallback can be written back later."""
    zf = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    names = set(zf.namelist())
    if "xl/richData/richValueRel.xml" not in names or "xl/metadata.xml" not in names:
        return []
    target = _richvalue_sheet_target(zf, sheet_name)
    if not target or target not in names:
        return []
    sheet_xml = ET.fromstring(zf.read(target))
    out = []
    for c in sheet_xml.iter(f"{_XML_NS}c"):
        vm = c.get("vm")
        if not vm:
            continue
        ref = c.get("r") or ""
        m = re.match(r"([A-Z]+)(\d+)", ref)
        if not m:
            continue
        col, row = m.group(1), int(m.group(2))
        v_el = c.find(f"{_XML_NS}v")
        out.append({
            "row": row, "col": col, "vm": int(vm),
            "t": c.get("t"), "v": (v_el.text if v_el is not None else None),
        })
    return out


def resolve_image_style_owners(ws, style_col, image_cells):
    """Pairs each vm-image cell found by extract_richvalue_image_cells
    with the style number that owned its row at capture time (read
    straight from the still-unmodified worksheet) - this is what lets
    the picture be re-attached to the right style's NEW row later, even
    after other styles above it grow and shift everything below down."""
    if not image_cells or style_col is None:
        return []
    owners = []
    for cell in image_cells:
        style_number = ws.cell(row=cell["row"], column=style_col).value
        if style_number is None:
            continue
        o = dict(cell)
        o["style_number"] = style_number
        owners.append(o)
    return owners


def detect_duplicate_cell_photos(image_owners):
    """A cell's `vm` attribute is a direct 1-based index into the workbook's
    valueMetadata list - two cells sharing the exact same `vm` value are not
    a coincidence, they point at the literal same rich-value record, and
    therefore the literal same underlying picture (confirmed by tracing
    metadata.xml -> rdrichvalue.xml -> richValueRel.xml -> the media part by
    hand on a real file: two different styles' SKETCH cells both carrying
    vm="7" turned out to both resolve to the same xl/media/imageN.png).
    This is never something this tool's own processing can cause - it only
    ever reads this attribute, never assigns a fresh one - so it has to
    already be sitting in the FR chart's own saved state, almost always
    from copying one style's whole row as a starting template for a new
    style in Excel and forgetting to replace that row's own photo. Because
    the tool faithfully preserves whatever `vm` a cell already has, a chart
    with this problem keeps showing the wrong (shared) photo for one of the
    two styles on every single run, regardless of which Balance Sheet gets
    combined that time - which is exactly why it can look like "the picture
    keeps going to the wrong style no matter what I upload".

    Returns [(vm, [style_number, ...]), ...] - one entry per `vm` value
    shared by 2 or more DIFFERENT styles' cells (styles repeated only
    because one style has several Balance Sheets this run are not
    duplicates of each other and are collapsed to one). [] when every
    picture's `vm` is unique to its own style, the normal/healthy case."""
    by_vm = {}
    for o in image_owners:
        by_vm.setdefault(o["vm"], []).append(o["style_number"])
    dupes = []
    for vm, styles in by_vm.items():
        uniq = []
        for s in styles:
            if s not in uniq:
                uniq.append(s)
        if len(uniq) > 1:
            dupes.append((vm, uniq))
    return dupes


def _col_letters_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n


def _graft_patch_cell_in_row(row_inner_xml, row_num, col, new_cell_xml):
    """row_inner_xml is just the <c> children of one <row>. Replaces the
    <c> at `col` if present, else splices new_cell_xml in at the right
    column-order position."""
    cell_pattern = re.compile(r'<c r="([A-Z]+)' + str(row_num) + r'"[^>]*?(?:/>|>.*?</c>)', re.DOTALL)
    cells = list(cell_pattern.finditer(row_inner_xml))
    target_col_num = _col_letters_to_num(col)
    for m in cells:
        if m.group(1) == col:
            return row_inner_xml[:m.start()] + new_cell_xml + row_inner_xml[m.end():]
    insert_at = len(row_inner_xml)
    for m in cells:
        if _col_letters_to_num(m.group(1)) > target_col_num:
            insert_at = m.start()
            break
    return row_inner_xml[:insert_at] + new_cell_xml + row_inner_xml[insert_at:]


def _graft_patch_worksheet_xml(sheet_xml_str, placements):
    """placements: [{row, col, vm, t, v}, ...]. Returns (patched_xml,
    failed) where failed lists any (row, col) whose <row> element could
    not be found at all (should not normally happen)."""
    failed = []
    for p in placements:
        row_num = p["row"]
        row_pattern = re.compile(r'(<row r="' + str(row_num) + r'"[^>]*>)(.*?)(</row>)', re.DOTALL)
        m = row_pattern.search(sheet_xml_str)
        if not m:
            failed.append((row_num, p["col"]))
            continue
        existing_s = None
        head_search = re.search(r'<c r="' + p["col"] + str(row_num) + r'"([^>]*)(?:/>|>)', m.group(2))
        if head_search:
            s_attr_m = re.search(r's="(\d+)"', head_search.group(1))
            if s_attr_m:
                existing_s = s_attr_m.group(1)
        s_part = f' s="{existing_s}"' if existing_s is not None else ""
        v_text = p["v"] if p["v"] is not None else "#VALUE!"
        t_attr = p["t"] or "e"
        new_cell = f'<c r="{p["col"]}{row_num}"{s_part} t="{t_attr}" vm="{p["vm"]}"><v>{v_text}</v></c>'
        new_inner = _graft_patch_cell_in_row(m.group(2), row_num, p["col"], new_cell)
        sheet_xml_str = (sheet_xml_str[:m.start()] + m.group(1) + new_inner
                          + m.group(3) + sheet_xml_str[m.end():])
    return sheet_xml_str, failed


def graft_richvalue_images(original_bytes, processed_bytes, sheet_name, owners, ws_after, style_col):
    """Re-attaches the 'Picture in Cell' images extract_richvalue_image_cells
    found in the ORIGINAL file (and openpyxl silently dropped on save)
    onto `processed_bytes`, at each owning style's new row (found by
    scanning `ws_after`, the already fully-processed worksheet, for that
    style number). Copies the untouched richData/media/metadata parts
    straight from the original zip and wires up the handful of
    references Excel needs for them (Content_Types, workbook
    relationships, and the `vm` attribute on each target cell) that
    openpyxl cannot write at all. Returns (final_bytes, info) where info
    is {"restored": n, "failed": [...]}; a no-op (returns processed_bytes
    unchanged) when there was nothing to restore."""
    if not owners:
        return processed_bytes, {"restored": 0, "failed": []}

    new_rows = {}
    for o in owners:
        sn = o["style_number"]
        if sn in new_rows:
            continue
        want_key = _style_number_key(sn)
        for r in range(1, ws_after.max_row + 1):
            v = ws_after.cell(row=r, column=style_col).value
            if v == sn or (want_key is not None and _style_number_key(v) == want_key):
                new_rows[sn] = r
                break

    placements = []
    skipped = []
    for o in owners:
        sn = o["style_number"]
        if sn not in new_rows:
            skipped.append((None, o["col"]))
            continue
        placements.append({
            "row": new_rows[sn], "col": o["col"], "vm": o["vm"],
            "t": o["t"], "v": o["v"],
        })

    orig_zip = zipfile.ZipFile(io.BytesIO(original_bytes))
    orig_names = set(orig_zip.namelist())

    richdata_parts = sorted(n for n in orig_names if n.startswith("xl/richData/"))
    media_parts = set()
    rels_name = "xl/richData/_rels/richValueRel.xml.rels"
    rels_text_orig = None
    if rels_name in orig_names:
        rels_text_orig = orig_zip.read(rels_name).decode("utf-8")
        rels_xml = ET.fromstring(rels_text_orig)
        for rel in rels_xml.iter(f"{_PKG_REL_NS}Relationship"):
            tgt = (rel.get("Target") or "").replace("../", "")
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            media_parts.add(tgt)

    proc_zip_in = zipfile.ZipFile(io.BytesIO(processed_bytes))
    proc_names = set(proc_zip_in.namelist())

    # openpyxl's own save always renumbers whatever floating-drawing media
    # IT recognizes starting fresh at image1.png, regardless of what the
    # original file called its own media - so an original richvalue media
    # filename like "xl/media/image1.png" colliding with something
    # openpyxl's save already wrote under that exact same name is the
    # COMMON case whenever a sheet has both Picture-in-Cell photos and
    # ordinary floating pictures, not a rare edge case. Skipping the copy
    # on a name match (the old behaviour) silently left openpyxl's
    # unrelated image sitting under that name forever, while
    # richValueRel.xml.rels still pointed at it - so every cell photo
    # quietly turned into whatever other picture happened to land on the
    # same filename. Each richvalue media file now always gets its own
    # guaranteed-fresh name instead (mirroring graft_drawing_images'
    # fresh_media_name approach below), and richValueRel.xml.rels is
    # rewritten to point at the new names.
    used_media_paths = set(proc_names)

    def _fresh_richvalue_media_name(ext):
        i = 1
        while f"xl/media/image{i}.{ext}" in used_media_paths:
            i += 1
        name = f"xl/media/image{i}.{ext}"
        used_media_paths.add(name)
        return name

    media_rename = {}  # original "xl/media/imageN.ext" -> fresh "xl/media/imageM.ext"
    for orig_media_path in sorted(media_parts):
        if orig_media_path not in orig_names:
            continue
        ext = orig_media_path.rsplit(".", 1)[-1] if "." in orig_media_path else "png"
        media_rename[orig_media_path] = _fresh_richvalue_media_name(ext)

    if rels_text_orig is not None and media_rename:
        rels_text_rewritten = rels_text_orig
        for orig_media_path, new_media_path in media_rename.items():
            old_target = "../" + orig_media_path[len("xl/"):]
            new_target = "../" + new_media_path[len("xl/"):]
            rels_text_rewritten = rels_text_rewritten.replace(
                f'Target="{old_target}"', f'Target="{new_target}"'
            )
    else:
        rels_text_rewritten = rels_text_orig

    non_media_richdata_parts = [p for p in richdata_parts if p not in media_parts]
    parts_to_copy = [p for p in (non_media_richdata_parts + ["xl/metadata.xml"])
                      if p in orig_names]

    # ---- [Content_Types].xml ----
    ct_xml = proc_zip_in.read("[Content_Types].xml").decode("utf-8")
    orig_ct_xml = orig_zip.read("[Content_Types].xml").decode("utf-8")
    ct_additions = []
    if 'Extension="png"' not in ct_xml:
        ct_additions.append('<Default Extension="png" ContentType="image/png"/>')
    for part in parts_to_copy:
        if part.startswith("xl/media/"):
            continue  # covered by the Default png entry above
        part_name = "/" + part
        if f'PartName="{part_name}"' in ct_xml:
            continue
        m = re.search(r'<Override PartName="' + re.escape(part_name) + r'"[^>]*/>', orig_ct_xml)
        if m:
            ct_additions.append(m.group(0))
    if ct_additions:
        ct_xml = ct_xml.replace("</Types>", "".join(ct_additions) + "</Types>")

    # ---- xl/_rels/workbook.xml.rels ----
    rels_xml_str = proc_zip_in.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    orig_rels_xml = orig_zip.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    existing_ids = set(re.findall(r'Id="(rId\d+)"', rels_xml_str))
    existing_targets = set(re.findall(r'Target="([^"]+)"', rels_xml_str))
    next_id_num = 1
    while f"rId{next_id_num}" in existing_ids:
        next_id_num += 1

    rel_additions = []
    for part in parts_to_copy:
        if part == "xl/metadata.xml":
            target = "metadata.xml"
        elif part.startswith("xl/richData/"):
            target = part[len("xl/"):]
        else:
            continue  # media isn't referenced at the workbook-rel level
        if target in existing_targets:
            continue
        rtype_m = re.search(r'<Relationship Id="rId\d+" Type="([^"]+)" Target="'
                             + re.escape(target) + r'"/>', orig_rels_xml)
        if not rtype_m:
            continue
        new_id = f"rId{next_id_num}"
        next_id_num += 1
        while f"rId{next_id_num}" in existing_ids:
            next_id_num += 1
        existing_ids.add(new_id)
        existing_targets.add(target)
        rel_additions.append(f'<Relationship Id="{new_id}" Type="{rtype_m.group(1)}" Target="{target}"/>')
    if rel_additions:
        rels_xml_str = rels_xml_str.replace("</Relationships>", "".join(rel_additions) + "</Relationships>")

    # ---- worksheet xml ----
    ws_target = _richvalue_sheet_target(zipfile.ZipFile(io.BytesIO(processed_bytes)), sheet_name)
    if ws_target and ws_target in proc_names:
        ws_xml_str = proc_zip_in.read(ws_target).decode("utf-8")
        ws_xml_str, patch_failed = _graft_patch_worksheet_xml(ws_xml_str, placements)
    else:
        ws_xml_str = None
        patch_failed = [(p["row"], p["col"]) for p in placements]

    # ---- rebuild zip ----
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in proc_zip_in.infolist():
            data = proc_zip_in.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = ct_xml.encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = rels_xml_str.encode("utf-8")
            elif ws_xml_str is not None and item.filename == ws_target:
                data = ws_xml_str.encode("utf-8")
            zout.writestr(item, data)
        for part in parts_to_copy:
            if part in proc_names:
                continue
            data = orig_zip.read(part)
            if part == rels_name and rels_text_rewritten is not None:
                data = rels_text_rewritten.encode("utf-8")
            zout.writestr(part, data)
        for orig_media_path, new_media_path in media_rename.items():
            zout.writestr(new_media_path, orig_zip.read(orig_media_path))

    final_bytes = out_buf.getvalue()

    # This whole function does fragile regex surgery on openpyxl's raw
    # XML output, which is only as reliable as openpyxl's exact output
    # format staying what it was when this was written and tested
    # against (a different openpyxl version writing attributes in a
    # different order, say, could make a lookup silently match nothing).
    # Rather than hand back a file that LOOKS done but is actually
    # malformed - Excel's own "repair this file?" prompt is a very late
    # and confusing place to discover that - validate the rebuilt zip
    # here and raise instead, so the app shows a clear error up front.
    problems = _validate_xlsx_zip_structure(final_bytes)
    if problems:
        raise EngineError("richvalue_graft_produced_invalid_zip: " + "; ".join(problems))

    info = {"restored": len(placements) - len(patch_failed), "failed": patch_failed + skipped}
    return final_bytes, info


def _validate_xlsx_zip_structure(xlsx_bytes):
    """Cheap structural sanity check on a rebuilt .xlsx zip: every XML/rels
    part parses, every part has content-type coverage in
    [Content_Types].xml (an Override or a Default for its extension), and
    every relationship target in every .rels file actually exists in the
    zip. Returns a list of human-readable problem strings (empty if
    everything checks out) - this is not a full OOXML validator, just the
    handful of things that have been seen to make Excel refuse a
    programmatically-rebuilt file and offer to "repair" it."""
    import posixpath
    problems = []
    try:
        zf = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    except Exception as e:
        return [f"not a valid zip: {e}"]

    if zf.testzip() is not None:
        problems.append("zip CRC check failed")

    names = zf.namelist()
    for n in names:
        if n.endswith(".xml") or n.endswith(".rels"):
            try:
                ET.fromstring(zf.read(n))
            except Exception as e:
                problems.append(f"{n}: XML parse failed ({e})")

    if "[Content_Types].xml" in names:
        try:
            ct = zf.read("[Content_Types].xml").decode("utf-8")
            default_exts = set(re.findall(r'<Default Extension="([^"]+)"', ct))
            override_parts = set(re.findall(r'<Override PartName="([^"]+)"', ct))
            for n in names:
                if n in ("[Content_Types].xml",) or n.endswith("/"):
                    continue
                part_name = "/" + n
                ext = n.rsplit(".", 1)[-1] if "." in n else ""
                if part_name in override_parts or ext in default_exts:
                    continue
                problems.append(f"{n}: no content-type coverage in [Content_Types].xml")
        except Exception as e:
            problems.append(f"[Content_Types].xml unreadable: {e}")

    for n in names:
        if not n.endswith(".rels"):
            continue
        base_dir = n.rsplit("_rels/", 1)[0]
        try:
            rels_xml = ET.fromstring(zf.read(n))
        except Exception:
            continue  # already reported above
        for rel in rels_xml:
            if rel.get("TargetMode") == "External":
                continue
            tgt = rel.get("Target") or ""
            if tgt.startswith("/"):
                resolved = tgt.lstrip("/")
            else:
                resolved = posixpath.normpath(posixpath.join(base_dir, tgt))
            if resolved not in names:
                problems.append(f"{n}: relationship target missing ({tgt})")

    return problems


# ---------------------------------------------------------------------------
# floating / grouped drawing images (e.g. two-up SKETCH swatches placed as
# plain pictures or a group shape, NOT Excel's "Picture in Cell" feature)
# ---------------------------------------------------------------------------
# openpyxl has a real, independent limitation here: whenever a drawing uses a
# GROUP shape that contains more than one picture, openpyxl silently drops
# every picture but one from that group the moment the workbook is loaded
# and saved back out - confirmed by a plain load+save round-trip of the
# user's own file with no other processing involved at all. The group
# itself still "looks" fine afterward (valid XML, no missing references)
# but its remaining content no longer matches its own recorded bounding
# box, which is exactly the kind of inconsistency Excel's own stricter
# parser flags with its "we found a problem with some content" repair
# prompt. The fix mirrors the Picture-in-Cell approach above: never let
# openpyxl's drawing writer be the source of truth for a sheet that has a
# drawing part at all - copy that part byte-for-byte from the ORIGINAL file
# instead, re-pointing only the handful of row numbers that place each
# top-level picture/group, via plain text surgery (not XML reserialization,
# which could subtly rewrite namespace prefixes some other part of the
# file still depends on).

_XDR_NS = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_DRAWING_ANCHOR_RE = re.compile(
    r'<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</xdr:\1>', re.DOTALL,
)
_DRAWING_FROM_ROW_RE = re.compile(r'(<xdr:from>.*?<xdr:row>)(\d+)(</xdr:row>.*?</xdr:from>)', re.DOTALL)
_DRAWING_TO_ROW_RE = re.compile(r'(<xdr:to>.*?<xdr:row>)(\d+)(</xdr:row>.*?</xdr:to>)', re.DOTALL)


def _worksheet_drawing_target(zf, ws_target):
    """Resolves a worksheet part path (e.g. "xl/worksheets/sheet1.xml") to
    the drawing part it embeds (e.g. "xl/drawings/drawing1.xml"), or None
    if that sheet has no drawing relationship at all - the normal case."""
    import posixpath
    names = set(zf.namelist())
    parts = ws_target.rsplit("/", 1)
    rels_name = parts[0] + "/_rels/" + parts[1] + ".rels"
    if rels_name not in names:
        return None
    sheet_bytes = zf.read(ws_target)
    m = re.search(rb'<drawing [^>]*r:id="(rId\d+)"', sheet_bytes)
    if not m:
        return None
    rid = m.group(1).decode("ascii")
    rels_xml = ET.fromstring(zf.read(rels_name))
    for rel in rels_xml.iter(f"{_PKG_REL_NS}Relationship"):
        if rel.get("Id") == rid:
            target = (rel.get("Target") or "")
            if target.startswith("/"):
                return target.lstrip("/")
            return posixpath.normpath(posixpath.join(parts[0], target))
    return None


def restore_drawing_row_heights(original_row_heights, ws_after, style_col, anchors, drawing_owners):
    """A floating image is pinned to absolute row positions, not to a
    cell's content, so it has no idea `fill_style_trim_grid` normalizes
    every trim-grid row it writes to this chart's standard ~50px height -
    including rows the ORIGINAL file had deliberately made much taller
    (160-350px) so a sketch/swatch photo floating over them would have
    room to breathe. Flattening those rows makes the same picture (still
    the same fixed pixel size) spill down into however many more rows it
    now takes to cover that height, visually overlapping whatever the next
    rows (often the next style's own block) now show. Unlike the drawing/
    richvalue-image/pivot-cache fixes elsewhere in this file, this isn't
    something openpyxl mishandles - it writes row heights perfectly fine
    on its own - so the fix is simply to set each affected row's height
    back to its ORIGINAL value, at its new (possibly grown/shifted)
    position, before `fr_wb.save()` ever runs; there is nothing left for a
    later raw-XML graft to repair. `original_row_heights` must be a plain
    {row_number: height} snapshot taken from the ORIGINAL worksheet BEFORE
    `process()` touches it - the live worksheet object cannot be reused
    here since `process()` mutates it in place. A no-op when there are no
    floating drawings at all."""
    if not anchors or not drawing_owners or style_col is None:
        return
    by_index = {a["index"]: a for a in anchors}
    blocks_after = enumerate_style_blocks(ws_after, style_col)
    new_start_by_style = {}
    for style_value, start, _end in blocks_after:
        new_start_by_style.setdefault(style_value, start)

    # A floating anchor's (row, rowOff) is relative to its OWN row's top
    # edge, which Excel positions by summing every row ABOVE it - so
    # restoring height only on the rows an anchor's own span literally
    # covers isn't enough: the style's header row (never covered by any
    # anchor's own span) and any plain "gap" row between the header and
    # where the first picture starts both still count toward that sum.
    # Leave either one flattened and the picture ends up sitting higher
    # than it should relative to its own header text, overlapping it -
    # exactly the same spill-over this function exists to prevent, just
    # one row up instead of one row down. So for each style, the whole
    # range from its block's very first row (offset 0, the header) through
    # the lowest row any of its own anchors reaches gets its original
    # height restored, not just the anchors' own rows.
    max_offset_end_by_style = {}
    for o in drawing_owners:
        a = by_index.get(o["index"])
        if a is None or a["from_row"] is None or o["style"] is None:
            continue
        span = o["row_span"] or 0
        end_offset = (o["row_offset"] or 0) + span
        cur = max_offset_end_by_style.get(o["style"])
        if cur is None or end_offset > cur:
            max_offset_end_by_style[o["style"]] = end_offset

    orig_start_by_style = {}
    for o in drawing_owners:
        a = by_index.get(o["index"])
        if a is None or a["from_row"] is None or o["style"] is None:
            continue
        orig_header_row = (a["from_row"] + 1) - (o["row_offset"] or 0)
        if o["style"] not in orig_start_by_style:
            orig_start_by_style[o["style"]] = orig_header_row

    for style, max_end in max_offset_end_by_style.items():
        if style not in new_start_by_style or style not in orig_start_by_style:
            continue
        new_start = new_start_by_style[style]
        orig_start = orig_start_by_style[style]
        for k in range(0, max_end + 1):
            orig_h = original_row_heights.get(orig_start + k)
            if orig_h is None:
                continue
            new_row = new_start + k
            cur_h = ws_after.row_dimensions[new_row].height
            if cur_h is None or cur_h < orig_h:
                ws_after.row_dimensions[new_row].height = orig_h


def extract_drawing_anchors(original_bytes, sheet_name):
    """Scans the ORIGINAL file's raw zip for a floating-drawing part (plain
    pictures and/or group shapes) attached to `sheet_name`. Returns
    (drawing_target, drawing_bytes, rels_target, rels_bytes, anchors) -
    all None/[] if that sheet has no drawing part at all. `anchors` is a
    list of {"index": i, "from_row": int|None, "to_row": int|None} (both
    0-indexed, i.e. straight off the XML) - one per TOP-LEVEL anchor
    element in drawing part order; `index` is that anchor's position
    among `_DRAWING_ANCHOR_RE` matches, used later to pair it back up."""
    zf = zipfile.ZipFile(io.BytesIO(original_bytes))
    names = set(zf.namelist())
    ws_target = _richvalue_sheet_target(zf, sheet_name)
    if not ws_target or ws_target not in names:
        return None, None, None, None, []
    drawing_target = _worksheet_drawing_target(zf, ws_target)
    if not drawing_target or drawing_target not in names:
        return None, None, None, None, []
    drawing_bytes = zf.read(drawing_target)
    d_parts = drawing_target.rsplit("/", 1)
    rels_target = d_parts[0] + "/_rels/" + d_parts[1] + ".rels"
    rels_bytes = zf.read(rels_target) if rels_target in names else None

    drawing_text = drawing_bytes.decode("utf-8")
    anchors = []
    for i, m in enumerate(_DRAWING_ANCHOR_RE.finditer(drawing_text)):
        text = m.group(0)
        fm = _DRAWING_FROM_ROW_RE.search(text)
        tm = _DRAWING_TO_ROW_RE.search(text)
        anchors.append({
            "index": i,
            "from_row": int(fm.group(2)) if fm else None,
            "to_row": int(tm.group(2)) if tm else None,
        })
    return drawing_target, drawing_bytes, rels_target, rels_bytes, anchors


def resolve_drawing_image_owners(ws_pre, style_col, anchors):
    """Pairs each anchor from extract_drawing_anchors with the style number
    owning its row at capture time (read from the still-unmodified
    worksheet), the same way resolve_image_style_owners does for
    Picture-in-Cell photos. `style` is None for an anchor that falls
    outside every style block (or has no row info at all, e.g. an
    absoluteAnchor) - graft_drawing_images gives those a safe fallback
    home instead of leaving them wherever they land."""
    if not anchors or style_col is None:
        return []
    blocks = enumerate_style_blocks(ws_pre, style_col)
    owners = []
    for a in anchors:
        if a["from_row"] is None:
            owners.append({"index": a["index"], "style": None, "row_offset": None, "row_span": None})
            continue
        excel_row = a["from_row"] + 1
        owner = None
        offset = None
        for style_value, start, end in blocks:
            if start <= excel_row <= end:
                owner = style_value
                offset = excel_row - start
                break
        span = (a["to_row"] - a["from_row"]) if a["to_row"] is not None else None
        owners.append({"index": a["index"], "style": owner, "row_offset": offset, "row_span": span})
    return owners


def _shift_drawing_anchor_text(anchor_text, new_from_row, new_to_row):
    def sub_from(m):
        return m.group(1) + str(new_from_row) + m.group(3)
    anchor_text = _DRAWING_FROM_ROW_RE.sub(sub_from, anchor_text, count=1)
    if new_to_row is not None:
        def sub_to(m):
            return m.group(1) + str(new_to_row) + m.group(3)
        anchor_text = _DRAWING_TO_ROW_RE.sub(sub_to, anchor_text, count=1)
    return anchor_text


def graft_drawing_images(original_bytes, processed_bytes, sheet_name, drawing_owners,
                          ws_after, style_col, styles_with_other_image=None, log=None):
    """Replaces whatever `processed_bytes` (an already openpyxl-saved
    workbook) ended up with for this sheet's floating-drawing part with a
    byte-faithful copy of the ORIGINAL drawing XML, with only each
    top-level anchor's row numbers updated to follow its owning style's
    new block position - sidestepping openpyxl's own drawing writer
    entirely, since it silently drops pictures out of a multi-picture
    group shape on every save (see the comment above this section). A
    no-op (returns `processed_bytes` unchanged) when the original sheet
    has no drawing part, or `drawing_owners` is empty. An anchor whose
    style can't be resolved is placed on the last style block (scanning
    backwards) that has no picture of its own through EITHER this
    mechanism or `styles_with_other_image` (styles already covered by a
    Picture-in-Cell photo) - if every block already has one, it's left
    exactly where it was and noted in `log`."""
    if not drawing_owners:
        return processed_bytes

    drawing_target, drawing_bytes, rels_target, rels_bytes, _anchors = extract_drawing_anchors(
        original_bytes, sheet_name
    )
    if drawing_target is None or drawing_bytes is None:
        return processed_bytes

    drawing_text = drawing_bytes.decode("utf-8")
    anchor_matches = list(_DRAWING_ANCHOR_RE.finditer(drawing_text))

    blocks = enumerate_style_blocks(ws_after, style_col)
    block_by_style = {}
    for style_value, start, _end in blocks:
        block_by_style.setdefault(style_value, start)

    has_image = set(styles_with_other_image or [])
    for o in drawing_owners:
        if o["style"] is not None and o["style"] in block_by_style:
            has_image.add(o["style"])
    candidates = [sv for sv, _start, _end in reversed(blocks) if sv not in has_image]

    new_rows_by_index = {}
    for o in drawing_owners:
        idx = o["index"]
        if idx >= len(anchor_matches):
            continue
        span = o["row_span"]
        if o["style"] is not None and o["style"] in block_by_style:
            new_start = block_by_style[o["style"]]
            new_from = (new_start - 1) + (o["row_offset"] or 0)
        elif candidates:
            target_style = candidates.pop(0)
            new_start = block_by_style[target_style]
            new_from = new_start - 1
            has_image.add(target_style)
            if log is not None:
                log.append(
                    f"연결된 스타일을 찾지 못한 사진 1개를 스타일({target_style})의 "
                    f"SKETCH 위치로 옮겼습니다 - 다른 스타일 사진이면 알려주세요."
                )
        else:
            # Leaving it at its literal original row (the old behaviour)
            # assumed the table never grows - fine for a stray image that
            # already sat safely below every style block in the ORIGINAL
            # file, but once earlier styles grow (more trim lines added
            # than the placeholder had room for), that same absolute row
            # number can land right on top of a later style's own block,
            # which is exactly what happened here: an orphan picture
            # originally well past the last style block ended up sitting
            # on the very next style's header the moment that style's
            # neighbours grew. Parking it a few rows below the LAST style
            # block's new (grown) position instead keeps it out of every
            # style's way regardless of how much growth happened.
            last_block_end = blocks[-1][2] if blocks else 0
            new_from = last_block_end + 5
            if log is not None:
                log.append("연결된 스타일을 찾지 못한 사진 1개를 표 맨 아래쪽으로 옮겨뒀습니다 - 확인해주세요.")
        new_to = (new_from + span) if span is not None else None
        new_rows_by_index[idx] = (new_from, new_to)

    if new_rows_by_index:
        pieces = []
        last_end = 0
        for i, m in enumerate(anchor_matches):
            pieces.append(drawing_text[last_end:m.start()])
            anchor_text = m.group(0)
            if i in new_rows_by_index:
                new_from, new_to = new_rows_by_index[i]
                anchor_text = _shift_drawing_anchor_text(anchor_text, new_from, new_to)
            pieces.append(anchor_text)
            last_end = m.end()
        pieces.append(drawing_text[last_end:])
        drawing_text = "".join(pieces)
    rebuilt_drawing_bytes = drawing_text.encode("utf-8")

    # ---- media: always copy the original drawing's own images in under
    # fresh, guaranteed-unused names, rather than trusting that whatever
    # path openpyxl (or an earlier richvalue graft) already used is free
    # or holds the same content - cheap, and avoids any chance of two
    # unrelated images ending up sharing one path. ----
    proc_zip_in = zipfile.ZipFile(io.BytesIO(processed_bytes))
    proc_names = set(proc_zip_in.namelist())
    orig_zip = zipfile.ZipFile(io.BytesIO(original_bytes))

    rels_text = rels_bytes.decode("utf-8") if rels_bytes else ""
    used_media_paths = set(proc_names)

    def fresh_media_name(ext):
        i = 1
        while f"xl/media/image{i}.{ext}" in used_media_paths:
            i += 1
        name = f"xl/media/image{i}.{ext}"
        used_media_paths.add(name)
        return name

    media_to_write = {}
    if rels_bytes:
        for m in list(re.finditer(r'Target="(\.\./media/[^"]+)"', rels_text)):
            rel_target = m.group(1)
            ext = rel_target.rsplit(".", 1)[-1]
            new_name = fresh_media_name(ext)
            orig_media_path = "xl/" + rel_target.replace("../", "")
            if orig_media_path in orig_zip.namelist():
                media_to_write[new_name] = orig_zip.read(orig_media_path)
            rels_text = rels_text.replace(
                f'Target="{rel_target}"', f'Target="../{new_name[len("xl/"):]}"'
            )
    rebuilt_rels_bytes = rels_text.encode("utf-8") if rels_bytes else None

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in proc_zip_in.infolist():
            data = proc_zip_in.read(item.filename)
            if item.filename == drawing_target:
                data = rebuilt_drawing_bytes
            elif rebuilt_rels_bytes is not None and item.filename == rels_target:
                data = rebuilt_rels_bytes
            zout.writestr(item, data)
        if rebuilt_rels_bytes is not None and rels_target not in proc_names:
            zout.writestr(rels_target, rebuilt_rels_bytes)
        for name, data in media_to_write.items():
            zout.writestr(name, data)

    final_bytes = out_buf.getvalue()
    problems = _validate_xlsx_zip_structure(final_bytes)
    if problems:
        raise EngineError("drawing_graft_produced_invalid_zip: " + "; ".join(problems))
    return final_bytes


class EngineError(Exception):
    """Raised with a status code (not a human message) so the caller (the
    Streamlit app) can localize it."""
    pass


# ---------------------------------------------------------------------------
# pivot caches - yet another part openpyxl cannot round-trip reliably
# ---------------------------------------------------------------------------
# A workbook with more than one pivot cache can come out of an openpyxl
# save with two different pivotCacheDefinitionN.xml.rels files pointing at
# the SAME (or a now-missing) pivotCacheRecords part, and the cacheId that
# workbook.xml's <pivotCaches> list pairs with each definition can even get
# swapped between two of them - confirmed with a plain load+save of the
# user's own file, no other processing involved. This tool never reads or
# changes pivot tables/caches at all, so the only safe fix (same idea as
# the drawing-image one above) is to bypass openpyxl's handling of the
# whole subsystem and re-attach the ORIGINAL file's pivot caches instead.

def _parse_pivot_caches(zf):
    """Returns [(cacheId, definition_part_path), ...] for every
    workbook-level pivot cache in an open zipfile.ZipFile, read from
    xl/workbook.xml + xl/_rels/workbook.xml.rels - independent of
    whatever relationship ids either file happens to use, since those are
    only ever local to one copy of the workbook and never meaningfully
    comparable between an original file and a processed one."""
    names = set(zf.namelist())
    if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
        return []
    wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {}
    for rel in rels_xml.iter(f"{_PKG_REL_NS}Relationship"):
        rid_to_target[rel.get("Id")] = rel.get("Target")
    pcs = wb_xml.find(f"{_XML_NS}pivotCaches")
    if pcs is None:
        return []
    out = []
    for pc in pcs.findall(f"{_XML_NS}pivotCache"):
        cache_id = pc.get("cacheId")
        rid = pc.get(f"{_REL_DOC_NS}id")
        target = rid_to_target.get(rid)
        if cache_id is None or not target:
            continue
        resolved = posixpath.normpath(posixpath.join("xl", target.lstrip("/")))
        out.append((cache_id, resolved))
    return out


def graft_pivot_caches(original_bytes, processed_bytes):
    """Re-attaches the ORIGINAL file's pivot caches (same cacheId -> own
    definition/records mapping, same bytes, nothing recomputed) onto
    `processed_bytes`, under freshly-picked relationship ids so there is
    no risk of colliding with whatever openpyxl's own save already
    assigned elsewhere. A no-op (returns `processed_bytes` unchanged) when
    the original file has no pivot caches at all - the normal case, and
    safe to call on every file for that reason."""
    orig_zip = zipfile.ZipFile(io.BytesIO(original_bytes))
    pivot_caches = _parse_pivot_caches(orig_zip)
    if not pivot_caches:
        return processed_bytes
    orig_names = set(orig_zip.namelist())

    proc_zip_in = zipfile.ZipFile(io.BytesIO(processed_bytes))
    proc_names = set(proc_zip_in.namelist())

    parts_to_copy = {}
    for _cache_id, def_target in pivot_caches:
        if def_target in orig_names:
            parts_to_copy[def_target] = orig_zip.read(def_target)
        def_dir, def_file = def_target.rsplit("/", 1)
        def_rels = f"{def_dir}/_rels/{def_file}.rels"
        if def_rels not in orig_names:
            continue
        parts_to_copy[def_rels] = orig_zip.read(def_rels)
        rels_xml = ET.fromstring(orig_zip.read(def_rels))
        for rel in rels_xml.iter(f"{_PKG_REL_NS}Relationship"):
            tgt = rel.get("Target") or ""
            resolved = posixpath.normpath(posixpath.join(def_dir, tgt))
            if resolved in orig_names:
                parts_to_copy[resolved] = orig_zip.read(resolved)

    # Whatever openpyxl itself wrote under xl/pivotCache/ that ISN'T part
    # of the restored set is a leftover from its own broken renumbering -
    # dropped rather than carried over, since nothing will reference it
    # once the relationships below are rebuilt from scratch.
    drop_paths = {p for p in proc_names if p.startswith("xl/pivotCache/")} - set(parts_to_copy)

    wb_rels_xml_str = proc_zip_in.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    wb_rels_xml_str = re.sub(
        r'<Relationship [^>]*Type="[^"]*relationships/pivotCacheDefinition"[^>]*/>',
        "", wb_rels_xml_str,
    )
    existing_ids = set(re.findall(r'Id="(rId\d+)"', wb_rels_xml_str))
    next_id_num = [1]

    def fresh_rid():
        while f"rId{next_id_num[0]}" in existing_ids:
            next_id_num[0] += 1
        rid = f"rId{next_id_num[0]}"
        existing_ids.add(rid)
        return rid

    cache_id_to_rid = {}
    rel_additions = []
    for cache_id, def_target in pivot_caches:
        rid = fresh_rid()
        cache_id_to_rid[cache_id] = rid
        rel_additions.append(
            f'<Relationship Id="{rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" '
            f'Target="{def_target[len("xl/"):]}"/>'
        )
    wb_rels_xml_str = wb_rels_xml_str.replace(
        "</Relationships>", "".join(rel_additions) + "</Relationships>"
    )

    wb_xml_str = proc_zip_in.read("xl/workbook.xml").decode("utf-8")
    # The root <workbook> element doesn't necessarily declare xmlns:r
    # itself (openpyxl's own output never does) - every other r:id-
    # bearing element in this same file (e.g. <sheet>) declares it
    # inline instead, so each <pivotCache> does too, rather than risking
    # an "unbound prefix" parse error.
    new_pivot_caches_xml = "<pivotCaches>" + "".join(
        '<pivotCache xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'cacheId="{cache_id}" r:id="{cache_id_to_rid[cache_id]}"/>'
        for cache_id, _def_target in pivot_caches
    ) + "</pivotCaches>"
    if re.search(r"<pivotCaches>.*?</pivotCaches>", wb_xml_str, flags=re.DOTALL):
        wb_xml_str = re.sub(
            r"<pivotCaches>.*?</pivotCaches>", new_pivot_caches_xml, wb_xml_str, count=1, flags=re.DOTALL,
        )
    else:
        # openpyxl dropped the element entirely - insert it right after
        # </sheets>, the canonical position in the schema.
        wb_xml_str = re.sub(r"(</sheets>)", r"\1" + new_pivot_caches_xml, wb_xml_str, count=1)

    ct_xml = proc_zip_in.read("[Content_Types].xml").decode("utf-8")
    orig_ct_xml = orig_zip.read("[Content_Types].xml").decode("utf-8")
    ct_additions = []
    for part in parts_to_copy:
        if not part.endswith(".xml") or part.endswith(".rels"):
            continue
        part_name = "/" + part
        if f'PartName="{part_name}"' in ct_xml:
            continue
        m = re.search(r'<Override PartName="' + re.escape(part_name) + r'"[^>]*/>', orig_ct_xml)
        if m:
            ct_additions.append(m.group(0))
    if ct_additions:
        ct_xml = ct_xml.replace("</Types>", "".join(ct_additions) + "</Types>")

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in proc_zip_in.infolist():
            if item.filename in drop_paths:
                continue
            data = proc_zip_in.read(item.filename)
            if item.filename == "xl/_rels/workbook.xml.rels":
                data = wb_rels_xml_str.encode("utf-8")
            elif item.filename == "xl/workbook.xml":
                data = wb_xml_str.encode("utf-8")
            elif item.filename == "[Content_Types].xml":
                data = ct_xml.encode("utf-8")
            elif item.filename in parts_to_copy:
                data = parts_to_copy[item.filename]
            zout.writestr(item, data)
        for path, data in parts_to_copy.items():
            if path not in proc_names:
                zout.writestr(path, data)

    final_bytes = out_buf.getvalue()
    problems = _validate_xlsx_zip_structure(final_bytes)
    if problems:
        raise EngineError("pivotcache_graft_produced_invalid_zip: " + "; ".join(problems))
    return final_bytes


def process(fr_wb, fr_sheet_name, balance_sheets, split_keyword="hangtag", log=None, styles_with_cell_photo=None):
    """balance_sheets: list of openpyxl Workbook objects (one per style).
    Mutates fr_wb in place. Returns a list of per-style result dicts.
    `status` is always a machine-readable code (see STATUS_* constants),
    never a human-language string, so the UI layer can localize it:
      - "ok"
      - "no_style"                 - could not find style number in Balance Sheet
      - "no_trim_section"          - could not find GENERAL TRIM section
      - "style_not_found_in_fr"    - style not present in the FR chart

    `styles_with_cell_photo`: style numbers that already have their own
    "Picture in Cell" rich-value SKETCH photo (see resolve_image_style_
    owners) - a second, separate way a style can already have a photo,
    invisible to this function's own ws._images-based view. Passed along
    so a stray plain picture never gets rescued onto a style that already
    has a photo through that other mechanism. Safe to leave as None for a
    file that doesn't use that feature at all.
    """
    ws = fr_wb[fr_sheet_name]
    meta_ws = get_or_create_meta_sheet(fr_wb)
    style_col, trim_col, banner_row, label_row, already_expanded, field_cols = find_fr_layout(ws, meta_ws)
    if style_col is None or trim_col is None:
        raise EngineError("fr_columns_not_found")

    # Captured before anything on the sheet changes - see
    # capture_floating_image_positions for why (openpyxl does not keep a
    # plain embedded picture's anchor in sync with row/column insertion the
    # way merges and formulas are kept in sync above).
    captured_images = capture_floating_image_positions(ws, style_col)

    if not already_expanded:
        # Always builds in canonical order, so no reorder is needed after.
        field_cols = setup_trim_grid_fresh(ws, trim_col, banner_row, label_row, style_col)
    else:
        field_cols = ensure_trim_fields(ws, banner_row, label_row, trim_col, field_cols)
        # Whatever order the fields happened to already be in (a legacy
        # template, or this tool's own earlier appended-at-the-end
        # columns) gets physically moved into the canonical order here.
        field_cols = reorder_trim_fields(ws, field_cols, label_row)

    # Banner text stays on banner_row; the 7 field names go on their own
    # dedicated label_row right below it - matching every other
    # section's own two-row header on this sheet.
    write_trim_banner_label(ws, banner_row, label_row, field_cols)

    # Save this exact layout so a later re-scan of this same file (a second
    # run) can recover it reliably even if the text-scan in find_fr_layout
    # finds nothing to classify - see save_fr_layout_to_meta / the
    # already_expanded-detection note on find_fr_layout above.
    save_fr_layout_to_meta(meta_ws, ws.title, field_cols)

    # First pass: just read each Balance Sheet's own style number and trim
    # rows - nothing is written to the FR chart yet, because several
    # Balance Sheets can legitimately share the SAME style number (e.g.
    # separate Oct-buy and Nov-buy files for one PI), and those need to be
    # combined into ONE write for that style - see the grouping step right
    # below for why.
    parsed = []  # [(entry_dict, data_or_None), ...] in original upload order
    for bs_wb in balance_sheets:
        bs_ws = bs_wb.worksheets[0]
        style_number = get_style_number(bs_ws)
        layout = find_trim_section_layout(bs_ws)
        entry = {"sheet": bs_ws.title, "style": style_number}
        if style_number is None:
            entry["status"] = "no_style"
            parsed.append((entry, None))
            continue
        if layout is None:
            entry["status"] = "no_trim_section"
            parsed.append((entry, None))
            continue
        rows_out = extract_trim_rows(bs_ws, layout, split_keyword=split_keyword)
        buy_month = detect_buy_month(bs_ws)
        parsed.append((entry, {"style": style_number, "rows_out": rows_out, "buy_month": buy_month}))

    # Group Balance Sheets that resolve to the SAME physical block in the
    # FR chart, preserving the order each block is first reached. Grouping
    # by the row each Balance Sheet's own style number actually resolves
    # to (via _find_style_row, read-only, against the still-untouched
    # sheet) - rather than by the style numbers' own text - is what makes
    # this also work for a block a person built by hand to cover more
    # than one real style at once (e.g. "1188870/1188870A", an Asia-fit
    # base style merged with its Global-fit "A" variant): those two
    # Balance Sheets' style numbers don't share a key by themselves, but
    # both resolve to that one same row, which is what actually matters
    # here. fill_style_trim_grid always fully replaces a style's existing
    # Item-through-AWB# rows on every call (by design, so a later re-run
    # of the SAME Balance Sheet never piles up duplicate rows) - calling
    # it once per Balance Sheet for a block that has more than one in
    # this run would therefore have each later call silently wipe out the
    # previous call's rows instead of combining them. Grouping first lets
    # every Balance Sheet for a block be combined into a single call
    # instead. A style number that resolves to no row at all is reported
    # now (nothing left to group it with) instead of being handed to
    # fill_style_trim_grid only to fail there the same way.
    style_groups = {}
    style_order = []
    for entry, data in parsed:
        if data is None:
            continue
        row = _find_style_row(ws, style_col, data["style"])
        if row is None:
            entry["status"] = "style_not_found_in_fr"
            continue
        if row not in style_groups:
            style_groups[row] = []
            style_order.append(row)
        style_groups[row].append((entry, data))

    for key in style_order:
        members = style_groups[key]
        style_number = members[0][1]["style"]

        if len(members) == 1:
            # The common case: exactly one Balance Sheet for this style -
            # unchanged from before.
            entry, data = members[0]
            res = fill_style_trim_grid(ws, style_col, field_cols, style_number, data["rows_out"],
                                        preserve_existing=False,
                                        prior_structured_count=0,
                                        prior_freeform_count=0,
                                        label_row=label_row,
                                        buy_month=data["buy_month"])
            if res is None:
                entry["status"] = "style_not_found_in_fr"
                continue
            entry.update(res)
            entry["status"] = "ok"
            entry["lines"] = len(data["rows_out"])
            entry["preserved_existing"] = False
            entry["buy_month"] = data["buy_month"]
            continue

        # Several Balance Sheets for this one style: stack all of their
        # trim rows together, in upload order, into a single combined
        # list, then write that once. fill_style_trim_grid's own
        # `buy_month` argument only ever tags the very first row of the
        # WHOLE block - fine for a single Balance Sheet, but it would
        # credit only whichever one happens to land first here and leave
        # every other member's buy untagged. So each member's OWN first
        # row is tagged with its OWN buy month (append_remark_text, same
        # helper fill_style_trim_grid itself uses) before stacking, and
        # the combined call is then made with buy_month=None so it is
        # never tagged a second time.
        combined_rows = []
        for entry, data in members:
            rows_out = data["rows_out"]
            if rows_out and data["buy_month"]:
                rows_out = list(rows_out)
                first = dict(rows_out[0])
                first["remark"] = append_remark_text(first.get("remark") or "", data["buy_month"])
                rows_out[0] = first
            combined_rows.extend(rows_out)

        res = fill_style_trim_grid(ws, style_col, field_cols, style_number, combined_rows,
                                    preserve_existing=False,
                                    prior_structured_count=0,
                                    prior_freeform_count=0,
                                    label_row=label_row,
                                    buy_month=None)
        for entry, data in members:
            if res is None:
                entry["status"] = "style_not_found_in_fr"
                continue
            entry.update(res)
            entry["status"] = "ok"
            entry["lines"] = len(data["rows_out"])
            entry["preserved_existing"] = False
            entry["buy_month"] = data["buy_month"]
            entry["combined_with_others"] = True

    results = [entry for entry, _ in parsed]

    # Runs every time (even on an already-expanded file), so it also
    # retroactively cleans up styles left over from earlier runs.
    clean_and_divide_style_blocks(ws, style_col, field_cols)

    # Real leftover border fragments (not just Excel's default gridline
    # display) past the sheet's actual content - e.g. a neighboring
    # section's own column losing its border on rows that got freshly
    # inserted during a block growth - are wiped here, every run.
    clean_trailing_columns(ws, field_cols, banner_row, style_col)

    # Every column from the very first one (Brand) through "FB/Trim Due" -
    # everything left of the Bulk FB/Trim Schedule section itself - mixes
    # top- and middle-aligned text depending on which template row it came
    # from, which reads as inconsistent once a cell has enough text to
    # actually show the difference. Pin all of it to top alignment, every
    # style block, every run, leaving horizontal alignment/wrap untouched.
    set_left_section_top_align(ws, style_col, trim_col)

    # The "messy from column X onward" look the user sees is not actual
    # cell formatting at all - it is Excel's own default gridline display
    # over the sheet's genuinely empty area beyond its real used range (no
    # cell there to style, so per-cell border/fill clearing can never
    # reach it, however far it's scanned). Turning off gridlines for the
    # whole sheet removes that clutter everywhere in one shot, and leaves
    # every explicitly-formatted cell (which is the entire rest of this
    # heavily-styled chart) looking exactly the same, since explicit
    # borders/fills render independently of this view setting.
    ws.sheet_view.showGridLines = False

    # Freezes everything down through the label row (the TRIM SCHEDULE
    # banner AND its 7 field labels below it) so both stay visible at
    # the top while scrolling down through every style's rows - only
    # the rows are frozen, not any columns.
    ws.freeze_panes = ws.cell(row=label_row + 1, column=1).coordinate

    # Re-anchor every plain embedded picture (SKETCH photos etc.) at the
    # same offset from its own style's block as it had before any of this
    # run's growth/rewrites happened - see capture_floating_image_positions
    # above for why this cannot just be left to openpyxl.
    restore_floating_image_positions(ws, style_col, captured_images, log=log,
                                      styles_with_other_image=styles_with_cell_photo)

    return results
