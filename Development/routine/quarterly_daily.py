"""Quarterly Performance mail intake and preparation for the existing SQL importer."""
from datetime import date
import json
from pathlib import Path
import re

from .files import extract_payload
from .vendor.fkp.domain import Month, ValidationError
from .vendor.fkp.office import Excel, matrix
from .vendor.fkp.persistence import dump, read
from .vendor.fkp.quarterly import SUFFIXES, extent, extract_monthly
from .vendor.fkp.quarterly_database import QuarterlyDatabase, validate_rows


TASK = "quarterly_daily"
SUBJECT = re.compile(
    r"^(?:(?:FW|FWD|RE):\s*)*OA[ _]+Performance[_ ]+Q(?P<quarter>[1-4])[_ ]+"
    r"(?P<month>[A-Za-z]{3})['’](?P<year>\d{2})\b.*?\bas(?:\s+of)?\s+"
    r"(?P<as_of>\d{2}/\d{2}/\d{4})\s*$", re.I,
)
BODY_ARCHIVE = re.compile(
    r"(?<![\w])(?:(?P<stamp>\d{6})_)?A10(?:XX|15)(?:_A10(?:XX|15))?_"
    r"Quarterly_OA_Performance_Q(?P<quarter>[1-4])_(?P<month>[A-Za-z]{3}\d{2})"
    r"\.zip\.(?:gpg|pgp)(?![\w.])", re.I,
)


def archive_date(stamp):
    try:
        return date(2000 + int(stamp[:2]), int(stamp[2:4]), int(stamp[4:6])).isoformat()
    except (TypeError, ValueError) as error:
        raise ValidationError("วันที่ในชื่อไฟล์ Quarterly ไม่ถูกต้อง") from error


def match_notice(subject, body, received_date):
    from .triggers import current_document_body, valid_date

    title = SUBJECT.fullmatch(subject)
    if title is None or re.search(r"\bAdjust\b", subject, re.I):
        return None
    try:
        month = Month.parse(f"{title['month']}-{title['year']}")
        as_of = valid_date(title["as_of"])
        quarter = (month.month - 1) // 3 + 1
        if not as_of or int(title["quarter"]) != quarter:
            raise ValidationError("วันที่หรือไตรมาสในหัวเมล Quarterly ไม่ถูกต้อง")
        if f"{as_of[2:4]}{as_of[6:8]}" != f"{month.month:02d}{month.year % 100:02d}":
            raise ValidationError("วันที่รายงาน Quarterly ไม่ตรงกับเดือนในหัวเมล")
        references = {m[0].casefold(): m for m in BODY_ARCHIVE.finditer(current_document_body(body))}
        if len(references) != 1:
            raise ValidationError("ต้องระบุชื่อไฟล์ Quarterly ในเมลเพียงหนึ่งไฟล์")
        named = next(iter(references.values()))
        token = month.label.replace("-", "").title()
        if int(named["quarter"]) != quarter or named["month"].casefold() != token.casefold():
            raise ValidationError("ไตรมาสหรือเดือนในชื่อไฟล์ Quarterly ไม่ตรงกับหัวเมล")
        stamp = named["stamp"] or received_date
        if not stamp or not re.fullmatch(r"\d{6}", stamp):
            raise ValidationError("ไม่พบวันที่รับไฟล์ Quarterly")
        stamped = archive_date(stamp)
        cutoff = f"{as_of[4:]}-{as_of[2:4]}-{as_of[:2]}"
        if stamped < cutoff:
            raise ValidationError("วันที่รับไฟล์ Quarterly ก่อนวันที่รายงาน")
        base = f"{stamp}_A1015_A1015_Quarterly_OA_Performance_Q{quarter}_{token}.zip"
        return {"archive_base": base, "month": month.label, "date_stamp": stamped, "as_of": cutoff}
    except ValidationError as error:
        return {"trigger_error": str(error)}


def find_source(folder, match):
    base = match["archive_base"].casefold()
    files = [path for path in Path(folder).iterdir()
             if path.name.casefold() in (base + ".gpg", base + ".pgp") and path.is_file()]
    if len(files) > 1:
        raise ValidationError("พบไฟล์ Quarterly ซ้ำ กรุณาตรวจสอบชื่อไฟล์")
    return files[0] if files else None


def latest_import_note(files):
    verified = (item for item in files.values()
                if item.get("status") == "success" and item.get("database") == "verified")
    latest = max(verified, key=lambda item: item.get("updated", ""), default=None)
    if latest is None:
        return ""
    records = latest.get("records")
    if records is None and latest.get("job"):
        try:
            receipt = json.loads((Path(latest["job"]) / "receipt.json").read_text(encoding="utf-8-sig"))
            records = receipt.get("result", {}).get("records")
        except (OSError, ValueError):
            pass
    stamp = Path(latest["source"]).name.split("_", 1)[0]
    detail = f"นำเข้าล่าสุด {records:,} แถว" if isinstance(records, int) else "ยืนยันการนำเข้าล่าสุด"
    mail_note = {
        "preparing": "รอยืนยันเมล",
        "pending": "รอยืนยันเมล",
        "unknown": "รอยืนยันเมล",
        "failed": "ส่งเมลไม่สำเร็จ",
    }.get(latest.get("mail"))
    return f"{detail} ({stamp})" + (f" | {mail_note}" if mail_note else "")


def confirmation_text(summary, count):
    delivery_date = date.fromisoformat(summary["date_stamp"]).strftime("%d/%m/%Y")
    report_date = date.fromisoformat(summary["email_as_of"]).strftime("%d/%m/%Y")
    lines = [
        f"นำเข้าข้อมูล Quarterly Performance เดือน {summary['month']} และตรวจสอบในฐานข้อมูลแล้ว",
        f"วันที่ไฟล์ {delivery_date}",
        f"ข้อมูล ณ วันที่ {report_date}",
        f"นำเข้าสำเร็จ {count:,} รายการ",
    ]
    if summary["held_buckets"]:
        lines.append(f"พักตรวจสอบ {summary['held_buckets']:,} Bucket")
    return "\n".join(lines)


def retained_workbook(state):
    folder = Path(state["job"])
    receipt = read(folder / "receipt.json")
    summary = receipt["result"]
    if receipt["status"] != "success" or summary.get("database") != "verified":
        raise ValidationError("ไม่พบหลักฐานการนำเข้า Quarterly ที่ยืนยันแล้ว")
    extracted = (folder / "Extracted").resolve()
    sources = read(Path(receipt["evidence"]) / "sources.json")
    for source, fingerprint in sources:
        workbook = Path(source).resolve()
        if workbook.name == summary["workbook"] and workbook.is_relative_to(extracted):
            return workbook, fingerprint, summary
    raise ValidationError("ไม่พบไฟล์ Excel Quarterly ในหลักฐานงานเดิม")


def prepare_rows(source, match, decrypt, job, fingerprint):
    job.progress(2, "ถอดไฟล์ Quarterly")
    extracted = extract_payload(source, job, decrypt, expected_archive_hash=fingerprint)
    job.verify_sources()
    workbooks = [path for path in extracted.rglob("*") if path.is_file()
                 and path.suffix.lower() in SUFFIXES and not path.name.startswith("~$")]
    if len(workbooks) != 1:
        raise ValidationError("ต้องพบไฟล์ Excel Quarterly เพียงหนึ่งไฟล์")
    month = Month.from_filename(workbooks[0])
    if month.label != match["month"]:
        raise ValidationError("เดือนในไฟล์ Excel Quarterly ไม่ตรงกับชื่อไฟล์ KDE")
    staged = job.stage(workbooks[0])
    catalog, records = [], []
    with Excel() as excel:
        book = excel.open(staged, readonly=True)
        for index, sheet in enumerate(book.Worksheets, 1):
            job.check()
            if sheet.Visible == -1:
                last, width = extent(sheet)
                if last and width >= 13:
                    data = matrix(sheet, f"A1:M{last}")
                    blocks, details = extract_monthly(sheet.Name, data, month, match["date_stamp"], bool(book.Date1904))
                    catalog.extend(blocks)
                    records.extend(details)
            job.progress(4 + 5 * index / book.Worksheets.Count, "ตรวจข้อมูล Quarterly: " + sheet.Name)
    held = {block["id"] for block in catalog if block["issues"]}
    ready = [row for row in records if row["block"] not in held]
    summary = {"source": Path(source).name, "workbook": workbooks[0].name, "month": month.label,
               "date_stamp": match["date_stamp"], "email_as_of": match["as_of"],
               "ready_rows": len(ready), "held_buckets": len(held), "held_rows": len(records) - len(ready)}
    dump(job.evidence / "quarterly_scan.json", summary | {"buckets": catalog,
         "issues": [{key: row[key] for key in ("Product", "Bucket", "source_row", "issue")}
                    for row in records if row["issue"]]})
    if not ready:
        raise ValidationError("ไม่พบข้อมูล Quarterly ที่พร้อมนำเข้า")
    validate_rows(ready)
    job.verify_sources()
    return ready, summary, job.sources[-1]
