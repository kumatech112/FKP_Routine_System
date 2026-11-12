"""Quarterly SQL adapter with scoped transactions and exact readback."""
from datetime import date, datetime, timedelta
from decimal import Decimal, localcontext
from pathlib import Path
import uuid

from .database import ComSql
from .domain import Month, ValidationError, number
from .persistence import dump, now


TABLES = {"daily": "dbo_QPFM_DAILY", "adjust": "dbo_QPFM_ADJUST"}
FIELDS = ("OANAME", "SELECT", "EFF", "SCORE", "RANK", "STD", "Product", "Bucket",
          "Date_stamp", "Add_date", "Month_n", "NO")
COLUMN_NAMES = {"EFF": "EFF %"}
SCHEMA_SQL = ("SELECT c.name AS FieldName,t.name AS TypeName,c.max_length AS MaxLength,"
              "c.precision AS PrecisionValue,c.scale AS ScaleValue,c.is_nullable AS NullableValue,"
              "c.is_computed AS ComputedValue,c.default_object_id AS DefaultValue "
              "FROM sys.columns c JOIN sys.types t ON c.user_type_id=t.user_type_id "
              "WHERE c.object_id=OBJECT_ID(?) ORDER BY c.column_id")


def reporting_date(month, folder_stamp, mode):
    if mode not in TABLES:
        raise ValidationError("เลือก Quarterly แบบ DAILY หรือ ADJUST")
    period = Month.parse(month)
    if mode == "adjust":
        return (period.next - timedelta(days=1)).isoformat()
    try:
        return date.fromisoformat(folder_stamp).isoformat()
    except (TypeError, ValueError) as error:
        raise ValidationError("วันที่โฟลเดอร์ Quarterly ไม่ถูกต้อง") from error


def identity(row):
    return tuple(str(row[name]).strip().casefold() for name in ("OANAME", "Product", "Bucket", "Date_stamp"))


def fit_decimal(value, column):
    precision = int(column["PrecisionValue"])
    scale = int(column["ScaleValue"])
    with localcontext() as context:
        context.prec = precision + 1
        limit = Decimal(1).scaleb(precision - scale)
        if column["TypeName"] == "money":
            fits_range = Decimal("-922337203685477.5808") <= value <= Decimal("922337203685477.5807")
        else:
            fits_range = value.copy_abs() < limit
        if fits_range:
            fixed = value.quantize(Decimal(1).scaleb(-scale))
            if fixed == value:
                return fixed
    raise ValidationError(f"ช่อง {column['FieldName']} ในฐานเก็บค่า {value} ตาม Excel ไม่ครบ กรุณาตรวจชนิดข้อมูล")


def validate_rows(rows):
    if not rows:
        raise ValidationError("ไม่มีข้อมูล Quarterly ที่เลือก")
    seen = set()
    for row in rows:
        if row.get("issue"):
            raise ValidationError(row["Product"] + " / " + row["Bucket"] + ": " + row["issue"])
        for name, size in (("OANAME", 50), ("Product", 100), ("Bucket", 100)):
            if not isinstance(row.get(name), str) or not row[name].strip() or len(row[name]) > size:
                raise ValidationError("ข้อความ Quarterly ว่างหรือยาวเกินฐาน: " + name)
        if row.get("SELECT") != 1:
            raise ValidationError("Quarterly นำเข้าเฉพาะ Selected = 1")
        try:
            date.fromisoformat(row["Date_stamp"])
            Month.parse(row["Month_n"])
        except (KeyError, TypeError, ValueError) as error:
            raise ValidationError("วันที่หรือเดือน Quarterly ไม่ถูกต้อง") from error
        number(row["SCORE"])
        number(row["EFF"])
        if row.get("STD") is not None:
            number(row["STD"])
        if row.get("RANK") is not None and not -2147483648 <= number(row["RANK"], 0) <= 2147483647:
            raise ValidationError("Rank Quarterly เกินขนาดฐาน")
        ident = identity(row)
        if ident in seen:
            raise ValidationError("พบ OA ซ้ำในชีต Bucket และวันที่เดียวกัน")
        seen.add(ident)
    return rows


def normalize(raw):
    row = {name: raw[name if name in raw else COLUMN_NAMES.get(name, name)] for name in FIELDS}
    selected = row["SELECT"]
    row["SELECT"] = int(selected) if isinstance(selected, bool) else int(number(selected, 0))
    row["EFF"] = number(row["EFF"])
    row["SCORE"] = number(row["SCORE"])
    row["STD"] = None if row["STD"] is None else number(row["STD"])
    row["RANK"] = None if row["RANK"] is None else int(number(row["RANK"], 0))
    for name in ("Date_stamp", "Add_date"):
        value = row[name]
        row[name] = value.date().isoformat() if isinstance(value, datetime) else value.isoformat() if isinstance(value, date) else str(value)[:10]
    row["NO"] = str(row["NO"]).strip("{}").lower()
    return row


class QuarterlyDatabase:
    def __init__(self, path, mode, sql=None):
        if mode not in TABLES:
            raise ValidationError("เลือก Quarterly แบบ DAILY หรือ ADJUST")
        self.path = Path(path)
        self.mode = mode
        self.table = "[dbo].[" + TABLES[mode].removeprefix("dbo_") + "]"
        self.sql = sql

    def __enter__(self):
        if self.sql is not None:
            return self
        if not self.path.is_absolute():
            raise ValidationError("ระบุพาธฐานข้อมูล Quarterly ให้ครบ")
        try:
            with self.path.open("rb"):
                pass
        except OSError as error:
            raise ValidationError("เปิดฐานข้อมูล Quarterly ไม่ได้: " + str(self.path)) from error
        import win32com.client
        dao = win32com.client.Dispatch("DAO.DBEngine.120")
        access = dao.OpenDatabase(str(self.path), False, True)
        try:
            table = access.TableDefs(TABLES[self.mode])
            expected = "dbo." + TABLES[self.mode].removeprefix("dbo_")
            if str(table.SourceTableName) != expected or not str(table.Connect).startswith("ODBC;"):
                raise ValidationError("ลิงก์ตาราง Quarterly ไม่ถูกต้อง")
            connection = str(table.Connect)
        finally:
            access.Close()
        self.sql = ComSql(connection)
        return self

    def __exit__(self, kind, error, traceback):
        self.sql.close()

    def schema(self):
        fields = self.sql.run(SCHEMA_SQL, [self.table])
        by_name = {field["FieldName"]: field for field in fields}
        columns = {}
        for name in FIELDS:
            column_name = COLUMN_NAMES.get(name, name)
            if column_name not in by_name:
                raise ValidationError("ฐาน Quarterly ไม่มีช่อง " + column_name + " กรุณาตรวจสอบโครงสร้างฐาน")
            columns[name] = by_name[column_name]
            if columns[name]["ComputedValue"]:
                raise ValidationError("ช่อง Quarterly เป็นสูตรในฐาน: " + column_name)
        expected_types = {"SELECT": ("bit", "int"), "SCORE": ("decimal", "numeric"),
                          "STD": ("decimal", "numeric"),
                          "EFF": ("money", "decimal", "numeric"), "RANK": ("int",),
                          "Date_stamp": ("date",), "Add_date": ("date",), "NO": ("uniqueidentifier",)}
        for name, types in expected_types.items():
            if columns[name]["TypeName"] not in types:
                raise ValidationError("ชนิดข้อมูล Quarterly ไม่ตรง: " + name)
        for name, size in (("OANAME", 50), ("Product", 100), ("Bucket", 100), ("Month_n", 6)):
            if columns[name]["TypeName"] != "nvarchar" or columns[name]["MaxLength"] < size * 2:
                raise ValidationError("ขนาดข้อความ Quarterly ไม่ตรง: " + name)
        for field in fields:
            if (field["FieldName"] not in {COLUMN_NAMES.get(name, name) for name in FIELDS} and not field["NullableValue"]
                    and not field["ComputedValue"] and not field["DefaultValue"]):
                raise ValidationError("ฐาน Quarterly มีช่องบังคับที่ไม่รู้จัก: " + field["FieldName"])
        return {"table": self.table, "fields": fields}

    def import_rows(self, rows, replace, job):
        validate_rows(rows)
        if any(row["Date_stamp"] != reporting_date(row["Month_n"], row["Date_stamp"], self.mode) for row in rows):
            raise ValidationError("วันที่ Quarterly ADJUST ต้องเป็นวันสุดท้ายของเดือนรายงาน")
        schema = self.schema()
        columns = {field["FieldName"]: field for field in schema["fields"]}
        stamp = now().date().isoformat()
        payloads = [normalize({name: row[name] for name in FIELDS if name not in ("STD", "Add_date", "NO")} |
                              {"STD": row.get("STD"), "Add_date": stamp, "NO": str(uuid.uuid4())}) for row in rows]
        for row in payloads:
            for name in ("EFF", "SCORE", "STD"):
                column = columns[COLUMN_NAMES.get(name, name)]
                if row[name] is not None:
                    row[name] = fit_decimal(row[name], column)
                elif not column["NullableValue"]:
                    raise ValidationError(f"ช่อง {name} ในฐาน Quarterly ต้องรองรับค่าว่าง")
        scopes = sorted({(row["Date_stamp"], row["Product"], row["Bucket"]) for row in rows})
        where = "[Date_stamp]=? AND [Product]=? AND [Bucket]=?"
        job.check()
        job.verify_sources()
        job.database_outcome = "unknown"
        self.sql.begin()
        committed = False
        commit_requested = False
        try:
            backups = []
            incoming_months = {(row["Date_stamp"], row["Product"], row["Bucket"]): row["Month_n"] for row in rows}
            for scope in scopes:
                job.check()
                old = self.sql.run(f"SELECT * FROM {self.table} WITH (UPDLOCK,HOLDLOCK) WHERE " + where, scope)
                if old and any(str(row["Month_n"]).strip() != incoming_months[scope] for row in old):
                    raise ValidationError("วันที่และ Bucket นี้มีข้อมูลคนละเดือน กรุณาตรวจสอบฐาน")
                if old and not replace:
                    raise ValidationError("มีข้อมูล Quarterly ในวันที่ ชีต และ Bucket ที่เลือกแล้ว")
                backups.append({"scope": scope, "rows": old})
            if self.schema() != schema:
                raise ValidationError("โครงสร้างฐาน Quarterly เปลี่ยนระหว่างทำงาน กรุณาลองใหม่")
            dump(job.evidence / "quarterly_before.json", {"table": self.table, "old": backups, "incoming": payloads})
            if replace:
                for scope in scopes:
                    job.check()
                    self.sql.run(f"DELETE FROM {self.table} WHERE " + where, scope, rows=False)
            for index, row in enumerate(payloads, 1):
                job.check()
                names = [name for name in FIELDS if row[name] is not None or name == "STD"]
                fields = ",".join("[" + COLUMN_NAMES.get(name, name) + "]" for name in names)
                placeholders = ",".join("NULL" if row[name] is None else "?" for name in names)
                values = [format(row[name], "f") if isinstance(row[name], Decimal) else row[name]
                          for name in names if row[name] is not None]
                self.sql.run(f"INSERT INTO {self.table} ({fields}) VALUES ({placeholders})", values, rows=False)
                job.progress(10 + 75 * index / len(payloads), f"นำเข้า Quarterly {index:,} / {len(payloads):,}")
            job.check()
            job.verify_sources()
            commit_requested = True
            self.sql.commit()
            committed = True
            job.database_outcome = "committed_unverified"
            dump(job.evidence / "quarterly_commit.json", {"rows": len(payloads), "table": self.table, "time": now().isoformat()})
            job.progress(90, "ตรวจสอบข้อมูล Quarterly หลังบันทึก")
            actual = []
            for scope in scopes:
                actual.extend(normalize(row) for row in self.sql.run(f"SELECT * FROM {self.table} WHERE " + where, scope))
            expected = {identity(row): row for row in payloads}
            if len(actual) != len(expected) or {identity(row): row for row in actual} != expected:
                raise ValidationError("บันทึก Quarterly แล้วแต่ตรวจสอบไม่ผ่าน กรุณาตรวจฐานก่อนเริ่มซ้ำ")
            job.database_outcome = "verified"
            dump(job.evidence / "quarterly_verified.json", {"rows": len(actual), "table": self.table, "verified": True})
            job.progress(99, f"นำเข้าและตรวจสอบ Quarterly แล้ว {len(actual):,} รายการ")
            return len(actual)
        except BaseException as error:
            if not commit_requested:
                self.sql.rollback()
                job.database_outcome = "not_saved"
            elif not committed:
                raise ValidationError("ยืนยันผลบันทึก Quarterly ไม่ได้ กรุณาตรวจฐานก่อนเริ่มซ้ำ") from error
            raise
