import os
import re
import logging
from typing import List, Optional, Tuple, Any
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from utils.file_treatment import (
    _generate_unique_folder,
    _generate_filename,
    _public_url,
)

def add_auto_sized_review_comment(cell, text: str, author: str = "AI Reviewer") -> None:
    """
    Adds a note to an Excel cell, adjusting the width and height so that all the text is visible.
    """
    if not text:
        return

    avg_char_width = 7
    px_per_line = 15
    base_width = 200
    max_width = 500
    min_height = 40

    width = min(max_width, base_width + len(text) * 2)
    chars_per_line = max(1, width // avg_char_width)
    lines = 0
    for paragraph in text.split("\n"):
        lines += -(-len(paragraph) // chars_per_line)  # ceil division
    height = max(min_height, lines * px_per_line)

    comment = Comment(text, author)
    comment.width = width
    comment.height = height
    cell.comment = comment


# ---------------------------------------------------------------------------
# Formula reference shifting (DEFECT 2 fix, v1.0.7)
#
# When an XLSX template lays out content away from A1 (start cell driven by
# the template's auto_filter, e.g. B5 with the default template), formulas
# supplied by the caller are written as if the content started at the
# top-left of the content area. To keep the formulas pointing at the right
# cells, RELATIVE A1-style references are shifted by the REAL template
# offset (start_row-1 rows, start_col-1 columns) before the cells are
# written into the template.
#
# Pragmatic regex-based approach (no external dependency). Documented
# limitations:
# - string literals ("...") inside a formula are skipped (not scanned);
# - tokens embedded in identifiers are not matched (lookarounds), which
#   avoids function names like LOG10 or sheet names like Sheet2;
# - cross-sheet references (preceded by '!', e.g. Sheet2!A1) are LEFT
#   UNCHANGED: data on other sheets is not offset by this template;
# - ABSOLUTE parts ($B$7, B$7, $B7) are never shifted;
# - a reference that would be shifted outside the grid (row/col < 1) is
#   left unchanged.
# ---------------------------------------------------------------------------

_CELL_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_.$!])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])"
)
_STRING_LITERAL_RE = re.compile(r'("(?:[^"]|"")*")')


def _shift_formula_refs(formula: str, delta_rows: int, delta_cols: int) -> str:
    """Shift RELATIVE A1-style cell references in an Excel formula.

    Absolute parts (prefixed with $) are preserved, string literals are not
    scanned, and cross-sheet references (preceded by '!') are left unchanged.
    See the module-level comment above for the documented limitations.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    from openpyxl.utils import column_index_from_string, get_column_letter

    def _replace(match):
        col_abs, col_letters, row_abs, row_digits = match.groups()
        if col_abs or row_abs:
            # Absolute column and/or row: never shifted
            return match.group(0)
        new_col = column_index_from_string(col_letters) + delta_cols
        new_row = int(row_digits) + delta_rows
        if new_col < 1 or new_row < 1:
            # Shifting would leave the grid: keep the reference unchanged
            return match.group(0)
        return f"{get_column_letter(new_col)}{new_row}"

    # re.split WITH a capturing group keeps the string literals in the
    # result, interleaved with the non-string parts: even indices are
    # non-string parts (scanned), odd indices are string literals (kept
    # verbatim, never scanned for cell references).
    parts = _STRING_LITERAL_RE.split(formula)
    shifted = []
    for idx, part in enumerate(parts):
        if idx % 2 == 0:
            shifted.append(_CELL_REF_RE.sub(_replace, part))
        else:
            shifted.append(part)
    return "".join(shifted)


def _shift_content_formula_refs(data, delta_rows: int, delta_cols: int):
    """Apply _shift_formula_refs to every formula cell of a 2D content grid.

    Non-string values and non-formula strings are returned unchanged;
    ragged rows are preserved as-is.
    """
    shifted_data = []
    for row in data:
        if isinstance(row, list):
            shifted_data.append([
                _shift_formula_refs(cell, delta_rows, delta_cols) if isinstance(cell, str) else cell
                for cell in row
            ])
        else:
            shifted_data.append(row)
    return shifted_data


def create_excel(
    data: List[List[Any]],
    filename: Optional[str],
    folder_path: Optional[str] = None,
    title: Optional[str] = None,
    xlsx_template_path: Optional[str] = None,
) -> dict:
    """
    Create an XLSX file using an optional template.

    Returns: {"url": public_url, "path": local_path}
    """
    log = logging.getLogger(__name__)
    log.debug("Creating Excel file with optional template")

    if folder_path is None:
        folder_path = _generate_unique_folder()

    if filename:
        filepath = os.path.join(folder_path, filename)
        os.makedirs(os.path.dirname(filepath), exist_ok=True)
        fname = filename
    else:
        filepath, fname = _generate_filename(folder_path, "xlsx")

    # Load template if provided
    template_loaded = False
    if xlsx_template_path:
        try:
            log.debug(f"Loading XLSX template from {xlsx_template_path} ...")
            wb = load_workbook(xlsx_template_path)
            template_loaded = True
            log.debug(f"Template loaded with {len(wb.sheetnames)} sheet(s)")
        except Exception as e:
            log.warning(f"Failed to load XLSX template: {e}")
            wb = Workbook()
    else:
        log.debug("No XLSX template, creating new workbook")
        wb = Workbook()

    ws = wb.active

    from openpyxl.utils import get_column_letter

    if title:
        # apply safe sheet title
        ws.title = "".join(c for c in title if c.isalnum() or c in (" ", "-", "_")).strip()[:31]
        # try replace a cell containing 'title' with actual title
        title_cell_found = False
        try:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and "title" in cell.value.lower():
                        cell.value = title
                        try:
                            from openpyxl.styles import Font
                            cell.font = Font(bold=True)
                        except Exception:
                            pass
                        log.debug(
                            f"Title '{title}' replaced at cell {get_column_letter(cell.column)}{cell.row}"
                        )
                        title_cell_found = True
                        break
                if title_cell_found:
                    break
        except Exception:
            pass

    # Start position can be influenced by auto_filter in template
    start_row, start_col = 1, 1
    if ws.auto_filter and ws.auto_filter.ref:
        try:
            from openpyxl.utils import range_boundaries
            start_col, start_row, _, _ = range_boundaries(ws.auto_filter.ref)
        except Exception:
            pass

    # DEFECT 2 fix (v1.0.7): when a template lays out content away from A1,
    # shift the RELATIVE cell references of caller-provided formulas by the
    # REAL template offset (start_row-1 rows, start_col-1 columns) so that
    # they keep pointing at the right cells (e.g. with the default template,
    # =B7*C7 becomes =C11*D11 and =SUM(E7:E10) becomes =SUM(F11:F14)).
    # Offset (0, 0) -> NO transformation at all: the default behavior without
    # template is strictly unchanged.
    delta_rows = start_row - 1
    delta_cols = start_col - 1
    formula_shift = None
    if template_loaded and data and (delta_rows != 0 or delta_cols != 0):
        data = _shift_content_formula_refs(data, delta_rows, delta_cols)
        formula_shift = {"rows": delta_rows, "cols": delta_cols}

    if not data:
        wb.save(filepath)
        return {
            "url": _public_url(folder_path, fname),
            "path": filepath,
            "start_cell": f"{get_column_letter(start_col)}{start_row}",
            "template_applied": template_loaded,
            "formula_shift": formula_shift,
        }

    template_border = ws.cell(start_row, start_col).border
    has_borders = template_border and any(
        [
            template_border.top.style,
            template_border.bottom.style,
            template_border.left.style,
            template_border.right.style,
        ]
    )

    # write grid and optionally apply borders
    # NOTE: rows may be "ragged" (rows of different lengths: empty rows [],
    # rows shorter than the first row, ...). Each row is handled with its OWN
    # length so that short rows simply leave trailing cells empty instead of
    # raising IndexError. Uniform tables keep the exact same behavior.
    rows_count = max(len(data) + 10, 50)
    max_cols = max((len(row) for row in data if isinstance(row, list)), default=0)
    cols_count = max(max_cols + 5, 20)

    for r in range(rows_count):
        row = data[r] if (r < len(data) and isinstance(data[r], list)) else None
        for c in range(cols_count):
            cell = ws.cell(row=start_row + r, column=start_col + c)

            if row is not None and c < len(row):
                cell.value = row[c]
                # bold header row
                if r == 0 and row[c]:
                    try:
                        from openpyxl.styles import Font
                        cell.font = Font(bold=True)
                    except Exception:
                        pass
                if has_borders:
                    try:
                        from openpyxl.styles import Border
                        cell.border = Border(
                            top=template_border.top,
                            bottom=template_border.bottom,
                            left=template_border.left,
                            right=template_border.right,
                        )
                    except Exception:
                        pass
            else:
                cell.value = None
                # clear residual styles
                try:
                    if cell.has_style:
                        from openpyxl.styles import Font, PatternFill, Border, Alignment
                        cell.font, cell.fill, cell.border, cell.alignment = (
                            Font(),
                            PatternFill(),
                            Border(),
                            Alignment(),
                        )
                except Exception:
                    pass

    # reset auto_filter to actual used range
    try:
        if data and max_cols > 0 and ws.auto_filter:
            ws.auto_filter.ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(start_col + max_cols - 1)}{start_row + len(data) - 1}"
    except Exception:
        pass

    # autosize columns (ragged-row safe: missing cells count as empty)
    try:
        if data:
            for c in range(max_cols):
                max_len = 0
                for r in range(len(data)):
                    row = data[r] if isinstance(data[r], list) else []
                    val = row[c] if c < len(row) else None
                    max_len = max(max_len, len(str(val)) if val is not None else 0)
                ws.column_dimensions[get_column_letter(start_col + c)].width = min(max_len + 2, 150)
    except Exception:
        pass

    wb.save(filepath)
    return {
        "url": _public_url(folder_path, fname),
        "path": filepath,
        "start_cell": f"{get_column_letter(start_col)}{start_row}",
        "template_applied": template_loaded,
        "formula_shift": formula_shift,
    }
