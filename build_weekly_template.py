"""
Generate a weekly plan Excel template (openpyxl) and optionally recalculate merges.
"""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

HEADER_ROW = 1
COL_WEEK = 1
COL_TIME = 2
COL_WORK = 3
COL_PLACE = 4
COL_IMPORTANCE = 5
COL_STATUS = 6
COL_NOTE = 7

HEADERS = ("星期", "时间段", "工作安排", "地点", "重要程度", "完成状态", "备注")

WEEKDAYS_CN = ("星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日")

HEADER_FILL = PatternFill(fill_type="solid", fgColor="2E8B57")
HEADER_FONT = Font(color="FFFFFF", bold=True)
THIN = Side(style="thin", color="B4B4B4")
BORDER_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

STAR_OPTIONS_5 = ("★", "★★", "★★★", "★★★★", "★★★★★")
STATUS_OPTIONS = ("完成", "未完成")


def _weekday_cn(d: date | None = None) -> str:
    d = d or date.today()
    return WEEKDAYS_CN[d.weekday()]


def _star_list_formula(max_stars: int = 5) -> str:
    opts = STAR_OPTIONS_5[:max_stars]
    return '"' + ",".join(opts) + '"'


def _default_star(max_stars: int) -> str:
    return "★" * max_stars


def _apply_border_range(ws: Worksheet, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER_THIN


def _style_header(ws: Worksheet) -> None:
    for col, text in enumerate(HEADERS, start=1):
        cell = ws.cell(row=HEADER_ROW, column=col, value=text)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _apply_border_range(ws, HEADER_ROW, HEADER_ROW, COL_WEEK, COL_NOTE)


def _merged_ranges_touching_block(
    ws: Worksheet, top: int, bottom: int, cols: tuple[int, ...]
) -> list[str]:
    """Return 'A2:A6' style ranges for merges in cols that overlap [top, bottom]."""
    out: list[str] = []
    for m in list(ws.merged_cells.ranges):
        min_c, min_r, max_c, max_r = m.min_col, m.min_row, m.max_col, m.max_row
        if min_r > bottom or max_r < top:
            continue
        if not set(range(min_c, max_c + 1)).intersection(cols):
            continue
        out.append(str(m))
    return out


def _unmerge_touching(ws: Worksheet, top: int, bottom: int, cols: tuple[int, ...]) -> None:
    for coord in _merged_ranges_touching_block(ws, top, bottom, cols):
        ws.unmerge_cells(coord)


def _normalize_anchor_value(ws: Worksheet, col: int, top: int, bottom: int) -> None:
    """If text exists below anchor in same column block, move to top cell (merge-safe)."""
    anchor = ws.cell(row=top, column=col)
    if anchor.value not in (None, ""):
        return
    for r in range(top + 1, bottom + 1):
        c = ws.cell(row=r, column=col)
        if c.value not in (None, ""):
            anchor.value = c.value
            c.value = None
            return


def count_effective_rows(
    ws: Worksheet,
    top: int,
    max_rows: int = 5,
    cols: tuple[int, ...] = (COL_WORK, COL_IMPORTANCE, COL_STATUS),
) -> int:
    n = 0
    for i in range(max_rows):
        r = top + i
        if any(ws.cell(row=r, column=c).value not in (None, "") for c in cols):
            n = i + 1
    return max(1, n) if n else 1


def recalculate_block_merges(
    ws: Worksheet,
    anchor_row: int,
    rows_per_block: int = 5,
    dynamic: bool = False,
    cols_to_merge: tuple[int, ...] = (COL_WEEK, COL_TIME, COL_PLACE),
) -> int:
    """
    Unmerge and remerge A/B/D for one block. Does not write C/E/F/G.
    Returns the number of rows merged for this block.
    """
    if dynamic:
        span = min(rows_per_block, count_effective_rows(ws, anchor_row, rows_per_block))
    else:
        span = rows_per_block
    bottom = anchor_row + span - 1

    _unmerge_touching(ws, anchor_row, anchor_row + rows_per_block - 1, cols_to_merge)
    for col in cols_to_merge:
        _normalize_anchor_value(ws, col, anchor_row, bottom)

    for col in cols_to_merge:
        letter = get_column_letter(col)
        ws.merge_cells(f"{letter}{anchor_row}:{letter}{bottom}")

    for col in cols_to_merge:
        cell = ws.cell(row=anchor_row, column=col)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _apply_border_range(ws, anchor_row, bottom, col, col)

    return span


def recalculate_merges(
    path: str | Path,
    sheet_name: str | None = None,
    first_block_row: int = 2,
    num_blocks: int = 1,
    rows_per_block: int = 5,
    dynamic: bool = False,
    output_path: str | Path | None = None,
) -> None:
    path, output_path = Path(path), Path(output_path) if output_path else Path(path)
    wb = load_workbook(path)
    ws = wb[sheet_name] if sheet_name else wb.active
    for b in range(num_blocks):
        anchor = first_block_row + b * rows_per_block
        recalculate_block_merges(ws, anchor, rows_per_block, dynamic=dynamic)
    wb.save(output_path)


def add_star_validation(ws: Worksheet, start_row: int, end_row: int, max_stars: int = 5) -> None:
    dv = DataValidation(
        type="list",
        formula1=_star_list_formula(max_stars),
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    col = get_column_letter(COL_IMPORTANCE)
    dv.add(f"{col}{start_row}:{col}{end_row}")


def add_status_validation(ws: Worksheet, start_row: int, end_row: int) -> None:
    dv = DataValidation(
        type="list",
        formula1="\"" + ",".join(STATUS_OPTIONS) + "\"",
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    col = get_column_letter(COL_STATUS)
    dv.add(f"{col}{start_row}:{col}{end_row}")


def build_template(
    output: str | Path,
    *,
    sheet_title: str = "周计划",
    num_blocks: int = 1,
    rows_per_block: int = 5,
    max_stars: int = 5,
    sample_date: date | None = None,
) -> Path:
    output = Path(output)
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = sheet_title[:31]

    _style_header(ws)

    first_row = HEADER_ROW + 1
    last_data_row = first_row + num_blocks * rows_per_block - 1

    for b in range(num_blocks):
        anchor = first_row + b * rows_per_block
        bottom = anchor + rows_per_block - 1
        recalculate_block_merges(ws, anchor, rows_per_block, dynamic=False)

        ws.cell(row=anchor, column=COL_WEEK, value=_weekday_cn(sample_date))
        ws.cell(row=anchor, column=COL_TIME, value="9:30-18:30")
        ws.cell(row=anchor, column=COL_PLACE, value="工作室")

        for r in range(anchor, bottom + 1):
            ws.cell(row=r, column=COL_WORK).alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=True
            )
            ws.cell(row=r, column=COL_IMPORTANCE).alignment = Alignment(
                horizontal="center", vertical="center"
            )
            ws.cell(row=r, column=COL_STATUS).alignment = Alignment(
                horizontal="center", vertical="center"
            )
            ws.cell(row=r, column=COL_NOTE).alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=True
            )

    # Sample rows (first block only)
    samples_c = ("例会准备", "需求整理", "联调与修复", "文档与复盘", "明日计划")
    samples_e = tuple(_default_star(max_stars) for _ in range(rows_per_block))
    samples_f = ("完成", "完成", "完成", "完成", "完成")
    r0 = first_row
    for i in range(rows_per_block):
        r = r0 + i
        ws.cell(row=r, column=COL_WORK, value=samples_c[i])
        ws.cell(row=r, column=COL_IMPORTANCE, value=samples_e[i])
        ws.cell(row=r, column=COL_STATUS, value=samples_f[i])

    _apply_border_range(ws, first_row, last_data_row, COL_WEEK, COL_NOTE)
    star_end = max(last_data_row, first_row + 499)
    add_star_validation(ws, first_row, star_end, max_stars=max_stars)
    add_status_validation(ws, first_row, star_end)

    for col in range(COL_WEEK, COL_NOTE + 1):
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = 14 if col == COL_WORK else 12

    wb.save(output)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description="Build weekly plan Excel or recalculate merges.")
    sub = parser.add_subparsers(dest="cmd")

    p_build = sub.add_parser("build", help="Create sample xlsx")
    p_build.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path(__file__).resolve().parent / "sample_weekly_plan.xlsx",
    )
    p_build.add_argument("--max-stars", type=int, default=5, choices=(3, 5), help="Star dropdown options (1..N)")

    p_recalc = sub.add_parser("recalc", help="Recalculate A/B/D merges in existing workbook")
    p_recalc.add_argument("path", type=Path)
    p_recalc.add_argument("--sheet", default=None)
    p_recalc.add_argument("--first-row", type=int, default=2)
    p_recalc.add_argument("--blocks", type=int, default=1)
    p_recalc.add_argument("--rows-per-block", type=int, default=5)
    p_recalc.add_argument("--dynamic", action="store_true")
    p_recalc.add_argument("--out", type=Path, default=None)

    args = parser.parse_args()
    if args.cmd is None:
        out = Path(__file__).resolve().parent / "sample_weekly_plan.xlsx"
        p = build_template(out, max_stars=3)
        print(f"Wrote: {p}")
        return
    if args.cmd == "recalc":
        out = args.out or args.path
        recalculate_merges(
            args.path,
            sheet_name=args.sheet,
            first_block_row=args.first_row,
            num_blocks=args.blocks,
            rows_per_block=args.rows_per_block,
            dynamic=args.dynamic,
            output_path=out,
        )
        print(f"Saved: {out}")
    else:
        out = args.output
        p = build_template(out, max_stars=args.max_stars)
        print(f"Wrote: {p}")


if __name__ == "__main__":
    main()
