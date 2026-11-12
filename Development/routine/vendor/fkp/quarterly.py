"""Quarterly monthly detail extraction from FKP Performance 6.4.2."""
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import InvalidOperation
import calendar
import re

from .domain import Month, ValidationError, key, number
from .quarterly_database import validate_rows


SUFFIXES = (".xls", ".xlsx", ".xlsm")


@dataclass(frozen=True)
class Block:
    sheet: str
    bucket: str
    start: int
    end: int
    visible_rows: tuple[int, ...]
    hidden_rows: tuple[int, ...]

    @property
    def address(self):
        return f"A{self.start}:M{self.end}"


def find_blocks(sheet, rows, hidden_rows, hidden_columns):
    """Find L/M anchors without assuming a fixed block length or month count."""
    anchors = [(index, str(row[12]).strip()) for index, row in enumerate(rows, 1)
               if len(row) >= 13 and str(row[11]).strip().casefold().rstrip(":").strip() == "bucket"
               and str(row[12] or "").strip()]
    blocks = []
    for (start, bucket), (next_start, _) in zip(anchors, anchors[1:] + [(len(rows) + 1, "")]):
        end = next_start - 1
        while end > start and (end in hidden_rows or not any(
                value not in (None, "") and col not in hidden_columns
                for col, value in enumerate(rows[end - 1][:13], 1))):
            end -= 1
        visible = tuple(row for row in range(start, end + 1) if row not in hidden_rows)
        hidden = tuple(row for row in range(start, next_start) if row in hidden_rows)
        blocks.append(Block(sheet, bucket, start, end, visible, hidden))
    return blocks


def extent(sheet):
    area = sheet.UsedRange
    options = dict(What="*", After=area.Cells(1, 1), LookIn=-4123, LookAt=2,
                   SearchDirection=2, MatchCase=False, SearchFormat=False)
    last = area.Find(SearchOrder=1, **options)
    if last is None:
        return 0, 0
    return last.Row, area.Find(SearchOrder=2, **options).Column


def header_month(value, date1904=False):
    if isinstance(value, (datetime, date)):
        return Month(value.year, value.month)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            stamp = datetime(1904, 1, 1) if date1904 else datetime(1899, 12, 30)
            stamp += timedelta(days=value)
            return Month(stamp.year, stamp.month)
        except (ValueError, OverflowError):
            return None
    match = re.fullmatch(r"([A-Za-z]+)[\s/\-]*(\d{2}|20\d{2})", str(value).strip())
    if match is None:
        return None
    names = {name.upper(): index for index in range(1, 13)
             for name in (calendar.month_abbr[index], calendar.month_name[index])}
    month = names.get(match[1].upper())
    return Month(2000 + int(match[2]) if len(match[2]) == 2 else int(match[2]), month) if month else None


def monthly_columns(rows, block, month, date1904):
    headers = [index for index in range(block.start, min(block.end, block.start + 6))
               if key(rows[index][0]) == "OA" and key(rows[index][1]) == "SELECTED"]
    if len(headers) != 1:
        raise ValidationError("ไม่พบหัวตาราง OA / Selected: " + block.sheet + " / " + block.bucket)
    header = headers[0]
    matching = [col for col in range(2, 11) if header_month(rows[header][col], date1904) == month]
    if len(matching) != 1:
        raise ValidationError("ไม่พบเดือนที่ตรงกับชื่อไฟล์ หรือเดือนซ้ำ: " + month.label + " / " + block.sheet + " / " + block.bucket)
    start = matching[0]
    metrics = [key(value).rstrip(".") for value in rows[header + 1][start:start + 3]]
    if start > 8 or metrics != ["EFF", "SCORE", "RANK"]:
        raise ValidationError("หัวข้อ EFF / Score / Rank ไม่ครบ: " + block.sheet + " / " + block.bucket)
    return header + 2, start


def displayed_measure(value):
    if isinstance(value, str) and value.strip() == "-":
        value = 0
    try:
        return str(number(value, 2))
    except InvalidOperation as error:
        raise ValidationError("ค่าทศนิยม Quarterly เกินขนาดที่รองรับ") from error


def block_std(header_rows):
    values = [row[1] for row in header_rows if key(row[0]).rstrip(":").strip() == "STD"]
    if len(values) > 1:
        raise ValidationError("พบหัว STD ซ้ำ")
    value = values[0] if values else None
    if value is None or (isinstance(value, str) and value.strip() in ("", "-")):
        return None
    if isinstance(value, int) and -2146826288 <= value <= -2146826239:
        raise ValidationError("พบข้อผิดพลาด Excel ใน STD")
    return displayed_measure(value)


def extract_monthly(sheet, rows, month, stamp, date1904=False):
    catalog, details = [], []
    for block in find_blocks(sheet, rows, set(), set()):
        first, col = monthly_columns(rows, block, month, date1904)
        block_id = f"{sheet}:{block.start}"
        std, std_issue = None, ""
        try:
            std = block_std(rows[block.start - 1:first - 2])
        except ValidationError as error:
            std_issue = f"ตรวจค่า STD ที่หัว Bucket แถว {block.start} ({error})"
        current = []
        for index in range(first, block.end):
            row = rows[index]
            name = str(row[0] or "").strip()
            if not re.fullmatch(r"OA\s*\d+", name, re.IGNORECASE) or key(row[1]) != "1":
                continue
            base = {"OANAME": name, "SELECT": 1, "EFF": row[col], "SCORE": row[col + 1],
                    "RANK": row[col + 2], "STD": std, "Product": sheet, "Bucket": block.bucket, "Date_stamp": stamp,
                    "Month_n": month.label, "block": block_id, "source_row": index + 1, "issue": ""}
            try:
                values = row[col:col + 3]
                if any(isinstance(value, int) and -2146826288 <= value <= -2146826239 for value in values):
                    raise ValidationError("พบข้อผิดพลาด Excel")
                eff, score = displayed_measure(values[0]), displayed_measure(values[1])
                raw_rank = values[2]
                rank = None if raw_rank in (None, "") else int(number(raw_rank, 0))
                base.update(EFF=eff, SCORE=score, RANK=rank)
                validate_rows([base])
            except ValidationError:
                base["issue"] = f"ตรวจค่า EFF / Score / Rank ที่แถว {index + 1}"
            if std_issue:
                base["issue"] = std_issue
            current.append(base)
        if current:
            catalog.append({"id": block_id, "sheet": sheet, "bucket": block.bucket,
                            "range": block.address, "rows": len(current), "issues": sum(bool(row["issue"]) for row in current)})
            details.extend(current)
    return catalog, details
