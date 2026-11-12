"""Independent five-stage Daily/Adjust processor that reproduces the legacy report steps.

Step 01 writes source values into the owner template so its layout, borders and number
formats are kept, then highlights OA 15 (Daily yellow; Adjust clears all colors first and
uses gray). Step 02 removes unused columns. Step 03 keeps eligible Buckets, inserts Bucket
separators, repairs rank headers, draws borders, sorts with Excel (formatting moves with
its row), numbers and ranks rows and builds BAYKAMC. Step 04 clears columns M onward and
adds the BAYKAMC percentage formula. Step 05 adds the database metadata layout.
"""
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import re

from .domain import Detail, Month, PRODUCTS, ValidationError, bucket_key, key, number, report_date, validate_details
from .office import CacheFilters, Excel, matrix
from .persistence import dump, now
from .workbook import Package

NO_FILL = -4142
SOLID_FILL = 1
LINE_NONE = -4142
CONTINUOUS = 1
HAIRLINE = 1
THIN = 2
EDGE_LEFT, EDGE_BOTTOM, EDGE_RIGHT = 7, 9, 10
INSIDE_VERTICAL, INSIDE_HORIZONTAL = 11, 12
CENTER = -4108
BLACK = 0
DAILY_OA15_COLOR = 0xFFFF
ADJUST_OA15_COLOR = 0xD9D9D9
LIGHT_YELLOW_COLOR = 10092543
PURPLE_HEADER_COLOR = 16751052
TEXT_COLUMNS = ("D", "BC", "CY")
STEP_LAST_COLUMN = {1: "AV", 2: "L", 3: "K", 4: "K", 5: "L"}
RANK_HEADER_TOKENS = ("EFF", "STANDARD", "SCORE", "RANK")
RANK_HEADER_LABELS = ("EFF.", "Standard", "Score", "Rank")
BLACKLIST_FRAGMENTS = ("TOTAL LEGAL MEASUREMENT", "LEG NOT BILL", "LEG BILL", "TOTAL ALL", "TOTAL LEGAL TYPE", "TOTAL LEGAL NON TYPE", "LEG BB")
METADATA_HEADERS = ("PRODUCT", "BUCKET", "DATE_STAMP", "ADD_DATE", "MONTH_n")
BAYKAMC_FORMULA_R1C1 = "=IF(RC[-8]<100,0,RC[-6]/RC[-7]*100/100)"


# ---------------------------------------------------------------- pure rules

def text(value):
    return "" if value is None else str(value).replace(" ", " ").strip()


def coerce(value):
    """Excel/VBA style number: text, blank and '-' become 0 for ordering decisions."""
    if value is None or isinstance(value, bool):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    match = re.match(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text(value).replace(",", ""))
    return float(match.group(0)) if match else 0.0


def is_sequence(value):
    if value is None or isinstance(value, bool):
        return False
    try:
        return number(value, 0) > 0
    except ValidationError:
        return False


def numeric_or_placeholder(value):
    if value in (None, "", "-"):
        return Decimal(0)
    return number(value)


def is_oa15(value):
    return re.sub(r"\s", "", key(value)) == "OA15"


def header_token(value):
    return re.sub(r"[^A-Z0-9]+", "", text(value).upper())


def canonical_bucket(value):
    return re.sub(r"[^A-Z0-9]+", "", re.sub(r"^BUCKET\s*:\s*", "", text(value).upper()))


def oa_key(value):
    match = re.fullmatch(r"OA0*(\d+)", re.sub(r"\s+", "", text(value).upper()))
    return f"OA{int(match.group(1))}" if match else ""


def padded(row, width=12):
    return tuple(row) + (None,) * max(0, width - len(row))


@dataclass
class Block:
    start: int
    end: int
    title: str
    header: int
    data: list[int]
    total: int


def blocks(grid, strict=True):
    starts = [i for i, row in enumerate(grid) if key(row[0]).startswith("BUCKET")]
    result = []
    for start, end in zip(starts, starts[1:] + [len(grid)]):
        header = next((i for i in range(start, end) if key(grid[i][1]).rstrip(".") == "NO" and key(grid[i][2]) == "NAME"), None)
        total = next((i for i in range(start, end) if key(grid[i][2]).startswith("TOTAL")), None)
        if header is None or total is None or total <= header:
            if strict:
                raise ValidationError("โครงสร้างตาราง Bucket ไม่ครบ")
            continue
        data = []
        for i in range(header + 1, total):
            if is_sequence(grid[i][1]):
                data.append(i)
            else:
                break
        result.append(Block(start, end, str(grid[start][0]), header, data, total))
    return result


def cleanup_rows(grid):
    """Step 01: remove blank/SAM names and OA rows whose adjusted unit is zero."""
    remove = set()
    for block in blocks(grid):
        remove.update(i for i in block.data if key(grid[i][2]) in ("", "SAM"))
        remove.update(i for i in block.data if len(grid[i]) > 6 and isinstance(grid[i][6], (int, float)) and grid[i][6] == 0)
        for i in range(block.header + 1, block.total):
            row = grid[i]
            if key(row[2]) == "SAM" and key(row[3]) == "SAM" and "SAM" in key(row[4]):
                remove.add(i)
    return sorted(remove)


def blacklist(title):
    normalized = " ".join(text(title).upper().split())
    return any(fragment in normalized for fragment in BLACKLIST_FRAGMENTS)


def oa15_row(grid, block):
    return next((i for i in block.data if is_oa15(grid[i][2])), None)


def keep_block(grid, block, mode):
    oa15 = oa15_row(grid, block)
    collected = any(numeric_or_placeholder(grid[i][5]) != 0 for i in block.data)
    keep = oa15 is not None and collected and not blacklist(block.title)
    if mode == "adjust" and oa15 is not None:
        keep = keep and numeric_or_placeholder(grid[oa15][5]) > 0
    return keep


def process_plan(grid, mode):
    """Rejected Bucket rows and Daily OA 15 rows whose blank Collected becomes 0."""
    remove, edits = set(), {}
    for block in blocks(grid):
        if not keep_block(grid, block, mode):
            remove.update(range(block.start, block.end))
            continue
        oa15 = oa15_row(grid, block)
        if mode == "daily" and grid[oa15][5] in (None, "", "-"):
            edited = list(grid[oa15])
            edited[5] = 0
            edits[oa15] = edited
    return sorted(remove), edits


def step03_rows_to_delete(grid, mode):
    """Legacy Step 03: keep rows 1-2 and kept Bucket title..TOTAL rows without empty A:C rows."""
    kept = set()
    for block in blocks(grid):
        if keep_block(grid, block, mode):
            kept.update(range(block.start, block.total + 1))
    return [i for i in range(2, len(grid)) if i not in kept or not any(text(v) for v in grid[i][:3])]


def separator_rows(grid):
    """Row indexes (0-based) where a blank row is inserted above every Bucket after the first."""
    titles = [i for i, row in enumerate(grid) if "BUCKET" in key(row[0])]
    return titles[1:]


def wo0_header_rows(grid):
    return [block.start + 1 for block in blocks(grid) if bucket_key(block.title) == "WO0" and block.header > block.start + 1]


def rank_header_repairs(grid, block):
    """Missing H:K labels in a Bucket header, written on the row above NO./NAME."""
    if block.header <= block.start + 1:
        return []
    rows = [padded(grid[i]) for i in range(block.start + 1, block.header)]
    repairs = []
    for column, token, label in zip(range(7, 11), RANK_HEADER_TOKENS, RANK_HEADER_LABELS):
        if not any(header_token(row[column]) == token for row in rows):
            repairs.append((block.header - 1, column, label))
    return repairs


def rank_headers_complete(grid, block):
    rows = [padded(grid[i]) for i in range(block.start + 1, block.header)]
    return all(any(header_token(row[c]) == t for row in rows) for c, t in zip(range(7, 11), RANK_HEADER_TOKENS))


def daily_sort_key(row):
    """Daily ascending key: unit > 100 first, then EFF desc and unit desc; zero EFF stays in its unit tier."""
    efficiency, units = coerce(row[7]), coerce(row[3])
    return (1 if units > 100 else 2), -efficiency, -units


def adjust_sort_key(row):
    """Adjust/BAYKAMC ascending key: EFF rows with unit > 100, other EFF rows, then zero EFF by Collected desc."""
    efficiency, units = coerce(row[7]), coerce(row[3])
    if efficiency != 0:
        return (1 if units > 100 else 2), -efficiency, -units
    return 3, -coerce(row[5]), 0.0


SORT_KEYS = {"daily": daily_sort_key, "adjust": adjust_sort_key}


def selected_blocks(grid, ranked=None):
    """Bucket tables to sort and number: all of them, or those flagged in ``ranked`` (one flag per Bucket)."""
    found = blocks(grid)
    if ranked is None:
        return found
    return [block for block, keep in zip(found, ranked, strict=True) if keep]


def border_code(row):
    a, b = text(row[0]).upper(), text(row[1]).upper()
    check = f"{text(row[1])} {text(row[2])}".upper()
    if not a and not check.strip():
        return 0
    if "BUCKET" in a or "BUCKET" in b:
        return 3
    if any(token in check for token in ("TOTAL", "INHOUSE", "NO.", "NAME", "UNIT", "MONTH")):
        return 2
    return 1


def border_groups(grid):
    """(first_row, last_row, code) groups from Excel row 2 with identical border codes."""
    groups = []
    for number_in_sheet, row in enumerate(grid[1:], start=2):
        code = border_code(padded(row))
        if groups and groups[-1][2] == code:
            groups[-1][1] = number_in_sheet
        else:
            groups.append([number_in_sheet, number_in_sheet, code])
    return [tuple(g) for g in groups]


def merged_metrics(row, partner=None):
    values = [numeric_or_placeholder(row[c]) + (numeric_or_placeholder(partner[c]) if partner else 0) for c in (3, 4, 5)]
    efficiency = Decimal(0) if values[0] < 100 or not values[1] else (values[2] / values[1] * 100).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return values, efficiency


def excel_serial(value):
    return float((value - date(1899, 12, 30)).days)


# ---------------------------------------------------------------- Excel operations

def delete_rows(sheet, indexes):
    groups = []
    for index in sorted(set(indexes)):
        rn = index + 1
        if groups and rn == groups[-1][1] + 1:
            groups[-1][1] = rn
        else:
            groups.append([rn, rn])
    for first, last in reversed(groups):
        sheet.Rows(f"{first}:{last}").Delete()


def last_row(sheet):
    last = sheet.Range("A:AV").Find(What="*", After=sheet.Range("A1"), LookIn=-4123, LookAt=2, SearchOrder=1, SearchDirection=2, MatchCase=False, SearchFormat=False)
    return int(last.Row) if last is not None else 1


def grid_for(sheet, last_column="L"):
    return matrix(sheet, f"A1:{last_column}{last_row(sheet)}")


def snapshot(book, path):
    book.SaveAs(str(path), FileFormat=51)
    return path


def copy_report_cells(app, source, target, address):
    previous = app.CopyObjectsWithCells
    app.CopyObjectsWithCells = False
    try:
        source.Range(address).Copy(Destination=target.Range("A1"))
        target.Range(address).Value2 = source.Range(address).Value2
    finally:
        app.CopyObjectsWithCells = previous


def column_letter(index):
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def column_number(letters):
    result = 0
    for char in letters:
        result = result * 26 + ord(char) - 64
    return result


def text_value(value):
    if value is None or isinstance(value, str):
        return value
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def copy_values_into_template(source, target):
    """Legacy export: keep the template's formats and write only the source values."""
    used = source.UsedRange
    first_row, first_column = int(used.Row), int(used.Column)
    rows, columns = int(used.Rows.Count), int(used.Columns.Count)
    values = [list(padded(row, columns)) for row in matrix(source, used.Address)]
    last = first_row + rows - 1
    target.UsedRange.ClearContents()
    for letter in TEXT_COLUMNS:
        offset = column_number(letter) - first_column
        if 0 <= offset < columns:
            target.Range(f"{letter}{first_row}:{letter}{last}").NumberFormat = "@"
            for row in values:
                row[offset] = text_value(row[offset])
    area = target.Range(target.Cells(first_row, first_column), target.Cells(last, first_column + columns - 1))
    area.Value2 = tuple(tuple(row) for row in values)


def last_content_cell(sheet, search_order):
    return sheet.Cells.Find(What="*", After=sheet.Cells(1, 1), LookIn=-4123, LookAt=2, SearchOrder=search_order, SearchDirection=2, MatchCase=False, SearchFormat=False)


def last_content_row(sheet):
    found = last_content_cell(sheet, 1)
    return int(found.Row) if found is not None else 0


def clear_trailing(sheet):
    """Clear formatting-only rows below the last real value or formula."""
    used = sheet.UsedRange
    first_row, first_column = int(used.Row), int(used.Column)
    last_used_row = first_row + int(used.Rows.Count) - 1
    last_used_column = first_column + int(used.Columns.Count) - 1
    content = last_content_row(sheet)
    start = max(content + 1, first_row)
    if start <= last_used_row:
        sheet.Range(sheet.Cells(start, first_column), sheet.Cells(last_used_row, last_used_column)).Clear()
    return content


def highlight(sheet, row, first_column, last_column, color):
    area = sheet.Range(f"{first_column}{row}:{last_column}{row}")
    area.Interior.Pattern = SOLID_FILL
    area.Interior.Color = color
    area.Font.Color = BLACK
    area.Font.Bold = True


def highlight_oa15_rows(sheet, first_column, last_column, color):
    count = 0
    for index, row in enumerate(grid_for(sheet, "C")):
        if index >= 2 and is_oa15(row[2]):
            highlight(sheet, index + 1, first_column, last_column, color)
            count += 1
    return count


def format_adjust_sheet(sheet, last_column):
    """Adjust: remove every color first, then make each OA 15 row gray and bold."""
    area = sheet.UsedRange
    if area.FormatConditions.Count:
        area.FormatConditions.Delete()
    area.Interior.Pattern = NO_FILL
    area.Interior.ColorIndex = NO_FILL
    area.Font.Color = BLACK
    grid = grid_for(sheet, "C")
    for block in blocks(grid, strict=False):
        if block.data:
            sheet.Range(f"A{block.data[0] + 1}:{last_column}{block.data[-1] + 1}").Font.Bold = False
    return highlight_oa15_rows(sheet, "A", last_column, ADJUST_OA15_COLOR)


def insert_separators(sheet):
    for index in reversed(separator_rows(grid_for(sheet, "C"))):
        sheet.Rows(index + 1).Insert()
        inserted = sheet.Rows(index + 1)
        inserted.Clear()
        inserted.Interior.Pattern = NO_FILL
        inserted.Interior.ColorIndex = NO_FILL
        inserted.Borders.LineStyle = LINE_NONE


def repair_rank_headers(sheet):
    grid = grid_for(sheet, "K")
    count = 0
    for block in blocks(grid):
        for row_index, column_index, label in rank_header_repairs(grid, block):
            cell = sheet.Cells(row_index + 1, column_index + 1)
            if bool(cell.MergeCells):
                cell = cell.MergeArea.Cells(1, 1)
            cell.Value2 = label
            cell.Font.Color = BLACK
            count += 1
    return count


def apply_borders(sheet):
    grid = grid_for(sheet, "K")
    if len(grid) < 2:
        return
    sheet.Range(f"A2:N{len(grid)}").Borders.LineStyle = LINE_NONE
    for first, last, code in border_groups(grid):
        if code <= 0:
            continue
        area = sheet.Range(f"B{first}:K{last}")
        area.Borders(EDGE_LEFT).LineStyle = CONTINUOUS
        area.Borders(EDGE_LEFT).Weight = THIN
        if code == 3:
            area.Borders(EDGE_RIGHT).LineStyle = LINE_NONE
        else:
            for edge in (EDGE_RIGHT, INSIDE_VERTICAL):
                area.Borders(edge).LineStyle = CONTINUOUS
                area.Borders(edge).Weight = THIN
        weight = HAIRLINE if code == 1 else THIN
        area.Borders(EDGE_BOTTOM).LineStyle = CONTINUOUS
        area.Borders(EDGE_BOTTOM).Weight = weight
        if last > first:
            area.Borders(INSIDE_HORIZONTAL).LineStyle = CONTINUOUS
            area.Borders(INSIDE_HORIZONTAL).Weight = weight
        if code in (2, 3):
            area.Font.Bold = False


def sort_buckets(sheet, mode, ranked=None):
    """Sort the selected Buckets' OA rows with Excel so fills, bold and borders stay with their row."""
    grid = grid_for(sheet, "K")
    targets = [b for b in selected_blocks(grid, ranked) if len(b.data) > 1]
    if not targets:
        return 0
    sort_key = SORT_KEYS[mode]
    sheet.Range("P1:T1").EntireColumn.Insert()
    try:
        helper = [[None, None, None] for _ in grid]
        for block in targets:
            for i in block.data:
                helper[i] = list(sort_key(padded(grid[i])))
        sheet.Range(f"P1:R{len(grid)}").Value2 = tuple(tuple(row) for row in helper)
        used = sheet.UsedRange
        last_column = max(int(used.Column) + int(used.Columns.Count) - 1, 85)
        sorted_rows = 0
        for block in targets:
            first, last = block.data[0] + 1, block.data[-1] + 1
            area = sheet.Range(sheet.Cells(first, 2), sheet.Cells(last, last_column))
            if area.MergeCells is None or bool(area.MergeCells):
                area.UnMerge()
            order = sheet.Sort
            order.SortFields.Clear()
            # Helper keys are stored negated where descending, so every key sorts ascending.
            for helper_column in ("P", "Q", "R"):
                order.SortFields.Add(Key=sheet.Range(f"{helper_column}{first}:{helper_column}{last}"), SortOn=0, Order=1, DataOption=0)
            order.SetRange(area)
            order.Header = 2
            order.MatchCase = False
            order.Orientation = 1
            order.Apply()
            sorted_rows += last - first + 1
        return sorted_rows
    finally:
        sheet.Range("P1:T1").EntireColumn.Delete()


def number_and_rank(sheet, ranked=None):
    grid = grid_for(sheet, "K")
    filled = 0
    for block in selected_blocks(grid, ranked):
        if not block.data or not rank_headers_complete(grid, block):
            continue
        first, last = block.data[0] + 1, block.data[-1] + 1
        values = tuple((n,) for n in range(1, last - first + 2))
        sheet.Range(f"B{first}:B{last}").Value2 = values
        sheet.Range(f"K{first}:K{last}").Value2 = values
        filled += len(values)
    return filled


def clear_unused_columns(sheet, last):
    for letter in ("A", "L"):
        area = sheet.Range(f"{letter}1:{letter}{last}")
        area.Interior.Pattern = NO_FILL
        area.Interior.ColorIndex = NO_FILL
        area.Borders.LineStyle = LINE_NONE


def finish_bucket_sheet(sheet, mode, ranked=None):
    """Shared Step 03 tail: borders, the mode's Excel sort, numbering/rank and column cleanup."""
    last = last_row(sheet)
    sheet.Range(f"L1:N{last}").Clear()
    apply_borders(sheet)
    sort_buckets(sheet, mode, ranked)
    number_and_rank(sheet, ranked)
    clear_unused_columns(sheet, last_row(sheet))
    clear_trailing(sheet)


def step03_sheet(sheet, mode):
    grid = grid_for(sheet)
    _, edits = process_plan(grid, mode)
    for index_row in edits:
        sheet.Range(f"F{index_row + 1}").Value2 = 0
    delete_rows(sheet, step03_rows_to_delete(grid, mode))
    insert_separators(sheet)
    # Daily only ranks Buckets whose source already has rank headers, so read them before
    # the WO0 heading row is removed and missing labels are restored.
    current = grid_for(sheet)
    ranked = [rank_headers_complete(current, block) for block in blocks(current)] if mode == "daily" else None
    delete_rows(sheet, wo0_header_rows(current))
    repair_rank_headers(sheet)
    finish_bucket_sheet(sheet, mode, ranked)


def keep_only_blocks(sheet, wanted):
    """Delete rows outside the wanted Bucket title..TOTAL ranges, then restore separators."""
    grid = grid_for(sheet)
    kept = set()
    for block in blocks(grid):
        if wanted(grid, block):
            kept.update(range(block.start, block.total + 1))
    delete_rows(sheet, [i for i in range(2, len(grid)) if i not in kept])
    insert_separators(sheet)


def block_map(grid, product):
    mapping = {}
    for block in blocks(grid):
        name = canonical_bucket(block.title)
        if not name or name in mapping:
            raise ValidationError(f"ชื่อ Bucket ไม่ถูกต้องหรือซ้ำใน {product}: {block.title}")
        mapping[name] = block
    return mapping


def oa_rows(grid, block, product):
    rows = {}
    for i in block.data:
        name = oa_key(grid[i][2])
        if not name or name in rows:
            raise ValidationError(f"ชื่อ OA ไม่ถูกต้องหรือซ้ำใน {product} {block.title}: {grid[i][2]}")
        rows[name] = grid[i]
    return rows


def inhouse_row(grid, block):
    return next((i for i in range(block.header + 1, block.total) if key(grid[i][2]) == "INHOUSE"), None)


def build_baykamc(book):
    """Legacy BAYKAMC: BAY Buckets shared with KAMC, OA values merged by OA name."""
    kamc, target = book.Worksheets("KAMC"), book.Worksheets("BAYKAMC")
    kamc_blocks = block_map(grid_for(kamc), "KAMC")
    shared = [name for name in block_map(grid_for(target), "BAY") if name in kamc_blocks]
    if not shared:
        raise ValidationError("ไม่พบ Bucket ที่ตรงกันระหว่าง BAY และ KAMC")
    keep_only_blocks(target, lambda grid, block: canonical_bucket(block.title) in shared)
    grid, other = grid_for(target), grid_for(kamc)
    for name, block in block_map(grid, "BAYKAMC").items():
        partner_block = kamc_blocks[name]
        partners = oa_rows(other, partner_block, "KAMC")
        oa_rows(grid, block, "BAY")
        totals = [Decimal(0)] * 3
        merged_count = 0
        for i in block.data:
            partner = partners.get(oa_key(grid[i][2]))
            values, efficiency = merged_metrics(grid[i], partner)
            target.Range(f"D{i+1}:F{i+1}").Value2 = (tuple(float(v) for v in values),)
            target.Range(f"H{i+1}").Value2 = float(efficiency)
            target.Range(f"H{i+1}").NumberFormat = "0.00"
            totals = [t + v for t, v in zip(totals, values)]
            merged_count += 1
        own, theirs = inhouse_row(grid, block), inhouse_row(other, partner_block)
        if own is None:
            raise ValidationError("ไม่พบแถว Inhouse ใน BAYKAMC " + block.title)
        values, efficiency = merged_metrics(grid[own], other[theirs] if theirs is not None else None)
        target.Range(f"D{own+1}:F{own+1}").Value2 = (tuple(float(v) for v in values),)
        target.Range(f"H{own+1}").Value2 = float(efficiency)
        target.Range(f"H{own+1}").NumberFormat = "0.00"
        totals = [t + v for t, v in zip(totals, values)]
        units, outstanding, collected = totals
        total_efficiency = Decimal(0) if units < 100 or not outstanding else (collected / outstanding * 100).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        target.Range(f"C{block.total+1}").Value2 = f"TOTAL {merged_count} OA"
        target.Range(f"D{block.total+1}:F{block.total+1}").Value2 = (tuple(float(v) for v in totals),)
        target.Range(f"H{block.total+1}").Value2 = float(total_efficiency)
        target.Range(f"H{block.total+1}").NumberFormat = "0.00"
    target.Calculate()
    keep_only_blocks(target, lambda grid, block: keep_block(grid, block, "adjust"))
    finish_bucket_sheet(target, "adjust")
    return target


def details_for(sheet, product, mode, month, stamp, mapping):
    grid = grid_for(sheet)
    result = []
    for block in blocks(grid):
        code = mapping.get(bucket_key(block.title))
        if code is None:
            raise ValidationError("ไม่พบรหัส Bucket " + block.title)
        if mode == "adjust" and oa15_row(grid, block) is None:
            raise ValidationError("ไม่พบ OA 15 ใน " + product + " " + block.title)
        for index in block.data:
            row = grid[index]
            if key(row[2]) in ("", "SAM"):
                raise ValidationError("ยังมีชื่อว่างหรือ SAM ในรายงาน")
            amount = numeric_or_placeholder(row[5])
            if mode == "adjust" and is_oa15(row[2]) and amount <= 0:
                raise ValidationError("OA 15 ไม่มี Collected ในรายงานตัวจบ")
            result.append(Detail(mode, month.label, stamp, key(row[2]), int(number(row[3], 0)), number(row[4], 4), number(amount, 4), product=product, bucket=code, efficiency=number(numeric_or_placeholder(row[7]), 4)))
    return result


def metadata_layout(sheet, product, mapping, stamp, added, month, last):
    """Legacy Step 05 H:L layout on the rows read before columns I:K and G were removed."""
    grid = grid_for(sheet, "K")
    plans = []
    for block in blocks(grid):
        header_start = next((i for i in range(block.start + 1, block.header + 1) if header_token(padded(grid[i])[7]) == "EFF"), max(block.header - 1, block.start + 1))
        plans.append((block, header_start, mapping[bucket_key(block.title)]))
    sheet.Columns("I:K").Delete()
    sheet.Columns("G:G").Delete()
    sheet.Range(f"H1:L{last}").Clear()
    for block, header_start, code in plans:
        header = sheet.Range(f"H{header_start+1}:L{block.header+1}")
        header.UnMerge()
        header.Interior.Color = PURPLE_HEADER_COLOR
        header.Font.Color = BLACK
        header.Font.Bold = False
        header.HorizontalAlignment = CENTER
        header.VerticalAlignment = CENTER
        header.Borders.LineStyle = CONTINUOUS
        header.Borders.Weight = THIN
        header.Value2 = tuple([METADATA_HEADERS] + [(None,) * 5] * (block.header - header_start))
        if not block.data:
            continue
        first, last_data = block.data[0] + 1, block.data[-1] + 1
        values = sheet.Range(f"H{first}:L{last_data}")
        values.Interior.Color = LIGHT_YELLOW_COLOR
        values.Font.Color = BLACK
        values.Font.Bold = False
        values.Borders.LineStyle = CONTINUOUS
        values.Borders.Weight = HAIRLINE
        sheet.Range(f"H{first}:I{last_data}").NumberFormat = "@"
        sheet.Range(f"J{first}:J{last_data}").NumberFormat = "yyyy-mm-dd"
        sheet.Range(f"K{first}:K{last_data}").NumberFormat = "dd/mm/yyyy"
        sheet.Range(f"L{first}:L{last_data}").NumberFormat = "@"
        values.Value2 = tuple((product, code, excel_serial(stamp), excel_serial(added), month.label) for _ in block.data)
    for letter, width in zip("HIJKL", (10, 13, 14, 14, 12)):
        sheet.Columns(letter).ColumnWidth = width
    used = sheet.UsedRange
    last_column = int(used.Column) + int(used.Columns.Count) - 1
    if last_column >= 13:
        sheet.Range(sheet.Cells(1, 13), sheet.Cells(last, last_column)).ClearContents()
    sheet.PageSetup.PrintArea = f"$A$1:$L${last}"


def finish_step(book, sheets, mode, step):
    daily_rules = []
    for name in sheets:
        sheet = book.Worksheets(name)
        if mode == "adjust":
            format_adjust_sheet(sheet, STEP_LAST_COLUMN[step])
            continue
        rightmost = last_content_cell(sheet, 2)
        if rightmost is None:
            continue
        last_column = column_letter(int(rightmost.Column))
        if not highlight_oa15_rows(sheet, "A", last_column, DAILY_OA15_COLOR):
            continue
        report = sheet.Range(f"A3:{last_column}{last_content_row(sheet)}")
        if report.FormatConditions.Count:
            # Rank rules can override a direct fill. Keep them for the other rows.
            formula = '=SUBSTITUTE(SUBSTITUTE(CLEAN($C3),CHAR(160),"")," ","")="OA15"'
            rule = report.FormatConditions.Add(2, 3, formula)  # Expression rules ignore the operator.
            rule.SetFirstPriority()
            rule.StopIfTrue = False
            rule.Interior.Color = DAILY_OA15_COLOR
            rule.Font.Bold = True
            daily_rules.append(rule)
    return daily_rules


def run_daily(source_path, mode, products, settings, job):
    if mode not in ("daily", "adjust") or not products or set(products) - set(PRODUCTS):
        raise ValidationError("เลือกงานและผลิตภัณฑ์ให้ถูกต้อง")
    if mode == "daily" and "BAYKAMC" in products:
        raise ValidationError("BAYKAMC ใช้ได้เฉพาะตัวจบ")
    month = Month.from_filename(source_path)
    staged = job.stage(source_path)
    template = job.stage(settings["templates"]["daily"])
    index = job.stage(settings["templates"]["index"])
    sources = [p for p in PRODUCTS if p != "BAYKAMC" and (p in products or "BAYKAMC" in products and p in ("BAY", "KAMC"))]
    sheets = list(sources)
    paths, records = [], []
    with Excel() as excel:
        source, book, index_book = excel.open(staged), excel.open(template), excel.open(index, readonly=True)
        mapping = {bucket_key(a): str(b) for a, b in matrix(index_book.Worksheets(1), "A2:B100") if a and b}
        report_day = report_date(source.Worksheets("SummaryByOACode").Range("A1").Value2, source.Worksheets("SummaryByOACode").Range("C3").Value2, month)
        stamp = report_day.isoformat()
        copy_report_cells(excel.app, source.Worksheets("SummaryByOACode"),
                          book.Worksheets("SummaryByOACode"), "A1:BF43")
        filters = CacheFilters(source, "Data_Per")
        native = source.Worksheets("PerformanceByProductBySystem")
        for index_number, product in enumerate(sources):
            job.check()
            target = book.Worksheets(product)
            entity, group, product_filter = [row[0] for row in matrix(target, "C5:C7")]
            filters.apply({"Entity": entity, "Product_Group": ["2IN1", "3IN1"] if group == "2IN1&3IN1" else group, "Product": product_filter}, job)
            native.Range("C5").Value2, native.Range("C6").Value2, native.Range("C7").Value2 = entity, group, product_filter
            excel.calculate()
            if last_row(native) < 22:
                raise ValidationError("ไม่พบตารางรายละเอียดในต้นทาง")
            copy_values_into_template(native, target)
            delete_rows(target, cleanup_rows(grid_for(target, "AV")))
            clear_trailing(target)
            job.progress(5 + 25 * (index_number + 1) / len(sources), "เตรียมข้อมูล " + product)
        for sheet in list(book.Worksheets):
            if sheet.Name not in sources + ["SummaryByOACode"]:
                sheet.Delete()
        for step in range(1, 6):
            job.check()
            if step == 2:
                for product in sources:
                    sheet = book.Worksheets(product)
                    for columns in ("J:AO", "H:H", "D:F"):
                        sheet.Columns(columns).Delete()
                    clear_trailing(sheet)
            elif step == 3:
                for product in sources:
                    job.check()
                    step03_sheet(book.Worksheets(product), mode)
                if "BAYKAMC" in products:
                    original_names = {s.Name for s in book.Worksheets}
                    pending = snapshot(book, job.folder / "adjust_before_baykamc.xlsx")
                    excel.close(book)
                    package = Package(pending)
                    package.clone_sheet("BAY", "BAYKAMC")
                    cloned = job.folder / "adjust_baykamc.xlsx"
                    package.save(cloned)
                    book = excel.open(cloned)
                    if {s.Name for s in book.Worksheets} != original_names | {"BAYKAMC"}:
                        raise ValidationError("ตรวจสอบการเพิ่มชีต BAYKAMC ไม่ผ่าน")
                    build_baykamc(book)
                    sheets.append("BAYKAMC")
            elif step == 4:
                for name in sheets:
                    sheet = book.Worksheets(name)
                    last = clear_trailing(sheet)
                    used = sheet.UsedRange
                    last_column = int(used.Column) + int(used.Columns.Count) - 1
                    if last_column >= 13:
                        sheet.Range(sheet.Cells(1, 13), sheet.Cells(max(last, 1), last_column)).Clear()
                    if name == "BAYKAMC":
                        grid = grid_for(sheet, "K")
                        for block in blocks(grid):
                            if block.data:
                                area = sheet.Range(f"L{block.data[0]+1}:L{block.data[-1]+1}")
                                area.FormulaR1C1 = BAYKAMC_FORMULA_R1C1
                                area.NumberFormat = "0.00%"
                        sheet.Calculate()
            elif step == 5:
                for sheet in list(book.Worksheets):
                    if sheet.Name not in list(products) + ["SummaryByOACode"]:
                        sheet.Delete()
                sheets = [p for p in PRODUCTS if p in products]
                added = now().date()
                for product in sheets:
                    sheet = book.Worksheets(product)
                    last = max(clear_trailing(sheet), last_row(sheet), 1)
                    records.extend(details_for(sheet, product, mode, month, stamp, mapping))
                    metadata_layout(sheet, product, mapping, report_day, added, month, last)
                validate_details(records)
            daily_rules = finish_step(book, sheets, mode, step)
            path = job.folder / (f"{step:02d}_" + Path(source_path).stem + ".xlsx")
            excel.calculate()
            snapshot(book, path)
            # Keep the saved rule; recreate it after the next step changes the range.
            for rule in daily_rules:
                rule.Delete()
            paths.append(path)
            job.progress(30 + step * 11, "บันทึกรายงานขั้นที่ " + str(step))
    job.verify_sources()
    dump(job.evidence / "daily_check.json", {"mode": mode, "products": products, "records": len(records), "steps": [str(p) for p in paths]})
    return records, [str(paths[-1])]
