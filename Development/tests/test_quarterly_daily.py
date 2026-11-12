"""Quarterly mail identity, database-only delivery, and safe import outcomes."""
from copy import deepcopy
from datetime import timedelta
import hashlib
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import Mock, patch
from zipfile import ZipFile

from routine.files import extract_payload
from routine.monitoring import MonitorState
from routine.outlook import MailRef, Outlook
from routine.quarterly_daily import find_source
from routine.settings import default_settings, dependency_checks
from routine.service import RoutineJob, mail_key
from routine.triggers import match_mail
from routine.vendor.fkp.domain import Month
from routine.vendor.fkp.persistence import digest, dump, now
from routine.vendor.fkp.quarterly import extract_monthly
from routine.vendor.fkp.quarterly_database import QuarterlyDatabase, SCHEMA_SQL
from routine.workflows import FileWorkflowService


SUBJECT = "OA Performance_Q4_Nov'26 สำหรับสำนักกฎหมาย as 08/11/2026"
BODY = "File Name: A10XX_Quarterly_OA_Performance_Q4_Nov26.zip.gpg"
ARCHIVE = "261109_A1015_A1015_Quarterly_OA_Performance_Q4_Nov26.zip.gpg"


class FixtureSql:
    def __init__(self, old_rows=()):
        self.rows = list(old_rows)
        self.commits = 0
        self.inserts = 0
        self.fail_readback = False

    def run(self, sql, args=(), rows=True):
        if sql == SCHEMA_SQL:
            types = {"OANAME": "nvarchar", "SELECT": "int", "EFF %": "decimal", "SCORE": "decimal",
                     "RANK": "int", "STD": "decimal", "Product": "nvarchar", "Bucket": "nvarchar", "Date_stamp": "date",
                     "Add_date": "date", "Month_n": "nvarchar", "NO": "uniqueidentifier"}
            return [{"FieldName": name, "TypeName": kind, "MaxLength": 200, "PrecisionValue": 18,
                     "ScaleValue": 2, "ComputedValue": False, "NullableValue": True, "DefaultValue": 0}
                    for name, kind in types.items()]
        if sql.startswith("SELECT"):
            found = deepcopy([row for row in self.rows if tuple(row[key] for key in
                              ("Date_stamp", "Product", "Bucket")) == tuple(args)])
            if self.fail_readback and self.commits and found:
                found[0]["STD"] = "999.99"
            return found
        if sql.startswith("INSERT INTO [dbo].[QPFM_DAILY]"):
            fields = re.findall(r"\[([^]]+)\]", sql.split("VALUES")[0])[2:]
            placeholders = sql.split("VALUES (", 1)[1].rstrip(")").split(",")
            parameters = iter(args)
            values = [None if placeholder == "NULL" else next(parameters) for placeholder in placeholders]
            self.rows.append({"RANK": None} | dict(zip(fields, values)))
            self.inserts += 1
            return []
        raise AssertionError(sql)

    def begin(self):
        self.before = deepcopy(self.rows)

    def commit(self):
        self.commits += 1

    def rollback(self):
        self.rows = self.before

    def close(self):
        pass


class QuarterlyDailyTests(TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / ARCHIVE
        self.source.write_bytes(b"Quarterly archive fixture")
        self.values = default_settings()
        self.values.update(logs_root=str(self.root / "Logs"), output_root=str(self.root / "Completed"))
        self.values["workflows"]["quarterly_daily"]["network_folder"] = str(self.root)

    def test_archive_date_is_distinct_from_email_as_of(self):
        match = match_mail("quarterly_daily", SUBJECT, BODY, received_date="261109")
        self.assertEqual((match["date_stamp"], match["as_of"], match["month"]), ("2026-11-09", "2026-11-08", "NOV-26"))
        self.assertEqual(find_source(self.root, match), self.source)
        old = match_mail("quarterly_daily", SUBJECT, BODY, received_date="261108")
        self.assertIsNone(find_source(self.root, old))
        mismatch = match_mail("quarterly_daily", SUBJECT, BODY.replace("Nov26", "Oct26"), received_date="261109")
        self.assertIn("trigger_error", mismatch)
        self.assertIsNone(match_mail("performance", SUBJECT, BODY, received_date="261109"))
        month_end = match_mail("quarterly_daily", SUBJECT.replace("08/11", "30/11"), BODY, received_date="261201")
        self.assertEqual((month_end["date_stamp"], month_end["as_of"], month_end["month"]),
                         ("2026-12-01", "2026-11-30", "NOV-26"))

    def test_reference_layout_extracts_only_selected_oa_in_matching_month(self):
        data = [[None] * 13 for _ in range(6)]
        data[0][:2] = ["STD :", 4.824]
        data[0][11:13] = ["Bucket", "WO1"]
        data[1][:8] = ["OA", "Selected", "Oct26", None, None, "Nov26", None, None]
        data[2][2:8] = ["EFF.", "Score", "Rank"] * 2
        data[3][:8] = ["OA 15", 1, 99, 99, 99, "-", 1.236, 4]
        data[4][:8] = ["OA 99", 0, 9, 9, 9, 9, 9, 9]
        data[5][:8] = ["OA 16", 1, 9, 9, 9, 2, None, 5]
        catalog, records = extract_monthly("FC", data, Month(2026, 11), "2026-11-09")
        self.assertEqual([(r["OANAME"], r["EFF"], r["SCORE"], r["RANK"]) for r in records if not r["issue"]],
                         [("OA 15", "0.00", "1.24", 4)])
        self.assertEqual(catalog[0]["issues"], 1)
        self.assertEqual([row["STD"] for row in records], ["4.82", "4.82"])
        data[0][1] = "invalid STD"
        catalog, records = extract_monthly("FC", data, Month(2026, 11), "2026-11-09")
        self.assertEqual(catalog[0]["issues"], 2)
        self.assertTrue(all("STD" in row["issue"] for row in records))

    def test_readiness_reports_unavailable_or_denied_source_without_delivery_requirements(self):
        self.values["database"] = str(self.source)
        self.values["gpg_path"] = str(self.source)
        self.values["mail"].update(send_from="", zip_attachment=True, zip_password_required=True)
        for error in (FileNotFoundError(), PermissionError()):
            with self.subTest(error=type(error).__name__), patch("winreg.OpenKey"), \
                 patch("routine.settings.os.scandir", side_effect=error):
                problems = dependency_checks(self.values, "quarterly_daily")
            self.assertEqual(problems, ["เปิดโฟลเดอร์ไฟล์ Quarterly ไม่ได้: " + str(self.root)])

    def run_fixture(self, sql, additional=(), notify=None, outlook=None, restart=True, std=None,
                    previous_job=None):
        match = match_mail("quarterly_daily", SUBJECT, BODY, received_date="261109")
        reference = MailRef("entry", "store", SUBJECT, BODY, match)

        outlook = outlook or Mock(spec=Outlook)
        service = FileWorkflowService(self.values, "quarterly_daily", outlook=outlook, notify=notify)
        if previous_job:
            key = hashlib.sha256((mail_key(reference) + "\0" + match["archive_base"].casefold()).encode()).hexdigest()
            fingerprint = digest(self.source)
            service.ledger.data["files"][fingerprint] = {
                "job": str(previous_job), "status": "failed", "database": "not_requested", "mail": "not_requested",
                "stage": "อ่านข้อมูล Quarterly", "last_error": "FileNotFoundError", "source": str(self.source),
            }
            service.ledger.update(key, fingerprint)
        record = {"OANAME": "OA 15", "SELECT": 1, "EFF": "2.17", "SCORE": "0.99", "RANK": 1, "STD": std,
                  "Product": "FC", "Bucket": "WO1", "Date_stamp": "2026-11-09", "Month_n": "NOV-26"}
        def prepare(source, match, decrypt, job, fingerprint):
            workbook = job.folder / "Extracted" / "Quarterly.xls"
            workbook.parent.mkdir()
            workbook.write_bytes(b"verified quarterly workbook")
            evidence = (str(workbook), digest(workbook))
            dump(job.evidence / "sources.json", [evidence])
            summary = {"held_buckets": 0, "date_stamp": match["date_stamp"], "email_as_of": match["as_of"],
                       "month": match["month"], "workbook": workbook.name}
            return [record], summary, evidence

        self.values["secrets"]["zip_password"] = "fixture-password"
        with patch.object(outlook, "scan_workflow", return_value=[reference, *additional]), \
             patch("routine.quarterly_daily.prepare_rows", side_effect=prepare), \
             patch("routine.quarterly_daily.QuarterlyDatabase", side_effect=lambda path, mode: QuarterlyDatabase(path, mode, sql)):
            results = service.poll()
            # Older versions put the verified row count only in the receipt.
            for item in service.ledger.data["files"].values():
                item.pop("records", None)
            service.ledger.save()
            if restart:
                service = FileWorkflowService(self.values, "quarterly_daily", outlook=outlook, notify=notify)
            self.assertEqual(service.poll(), [])
        self.assertEqual(len(results), 1)
        self.assertTrue(self.source.is_file())
        self.assertFalse((self.root / "Completed").exists())
        return results[0]

    def test_archive_snapshot_survives_source_removal(self):
        archive = self.root / "quarterly.zip"
        with ZipFile(archive, "w") as payload:
            payload.writestr("Quarterly.xls", b"fixture")
        service = FileWorkflowService(self.values, "quarterly_daily")
        job = RoutineJob(self.root / "attempt", service.settings)
        extracted = extract_payload(archive, job, {}, expected_archive_hash=digest(archive))
        archive.unlink()
        job.verify_sources()
        self.assertEqual((extracted / "Quarterly.xls").read_bytes(), b"fixture")

    def test_retries_previous_missing_archive_before_sql(self):
        self.values["mail"]["workflow_recipients"]["quarterly_daily"]["to"] = []
        sql = FixtureSql()
        old = self.root / "previous"
        old.mkdir()
        (old / "receipt.json").write_text("prior evidence", encoding="utf-8")
        result = self.run_fixture(sql, previous_job=old)
        self.assertEqual(result["status"], "success")
        self.assertEqual((sql.commits, sql.inserts), (1, 1))
        self.assertEqual((old / "receipt.json").read_text(encoding="utf-8"), "prior evidence")

    def test_import_commits_and_reads_back_without_delivery(self):
        sql = FixtureSql()
        self.values["mail"]["workflow_recipients"]["quarterly_daily"]["to"] = []
        result = self.run_fixture(sql, std="4.82")
        self.assertEqual(result["status"], "success")
        self.assertEqual((sql.commits, sql.inserts), (1, 1))
        self.assertEqual(sql.rows[0]["EFF %"], "2.17")
        self.assertEqual(sql.rows[0]["STD"], "4.82")
        self.assertEqual(result["result"]["database"], "verified")
        self.assertEqual(result["result"]["mail"], "not_requested")

    def test_verified_import_stays_visible_with_an_older_pending_archive(self):
        sql = FixtureSql()
        self.values["mail"]["workflow_recipients"]["quarterly_daily"]["to"] = []
        older = match_mail("quarterly_daily", SUBJECT, BODY, received_date="261108")
        events = []
        self.run_fixture(sql, [MailRef("older", "store", SUBJECT, BODY, older)], events.append)
        task = "quarterly_daily"
        monitor = MonitorState(self.values["workflows"])
        for event in events:
            monitor.apply({**event, "task": task})
        monitor.apply({"kind": "poll_wait", "task": task,
                       "next_check": (now() + timedelta(minutes=1)).isoformat()})
        self.assertIn("1 แถว (261109) | รอ 261108", monitor.visible_step(task))
        self.assertEqual(events[-1]["pending_sources"], [older["archive_base"]])
        self.assertEqual(sum(event["kind"] == "complete" for event in events), 1)
        self.assertEqual((sql.commits, sql.inserts), (1, 1))

    def test_forwards_one_encrypted_zip_after_verified_import(self):
        from types import SimpleNamespace
        import pyzipper
        sql = FixtureSql()
        sender = "sender@example.test"
        recipient = "owner@example.test"
        team = "Quarterly Team"
        cc = "copy@example.test"
        self.values["mail"]["send_from"] = sender
        self.values["mail"]["workflow_recipients"]["quarterly_daily"].update(
            to=[recipient, team], cc=[cc], body_template="Obsolete profile text")
        self.values["mail"]["send_immediately"] = True
        outlook = object.__new__(Outlook)
        message = Mock()
        message.Recipients.Count = 0
        message.Recipients.ResolveAll.return_value = True
        message.Attachments.Count = 0
        message.Attachments.Add.side_effect = lambda path: setattr(message.Attachments, "Count", 1)
        message.HTMLBody = "<p>Quarterly notice</p>"
        original = Mock()
        original.Forward.return_value = message
        outlook.session = SimpleNamespace(Accounts=[SimpleNamespace(SmtpAddress=sender)])
        outlook.original = Mock(return_value=original)

        def check_send():
            self.assertEqual(sql.commits, 1)
            self.assertEqual(message.Attachments.Count, 1)
            self.assertEqual([call.args[0] for call in message.Recipients.Add.call_args_list],
                             [recipient, team, cc])
            self.assertIn("Quarterly Performance เดือน NOV-26", message.HTMLBody)
            self.assertIn("09/11/2026", message.HTMLBody)
            self.assertIn("08/11/2026", message.HTMLBody)
            self.assertIn("1 รายการ", message.HTMLBody)
            self.assertNotIn("Obsolete profile text", message.HTMLBody)
            attachment = Path(message.Attachments.Add.call_args.args[0])
            self.assertEqual(attachment.suffix, ".zip")
            with pyzipper.AESZipFile(attachment) as archive:
                self.assertEqual(archive.namelist(), ["Quarterly.xls"])
                with self.assertRaises(RuntimeError):
                    archive.read("Quarterly.xls")
                self.assertEqual(archive.read("Quarterly.xls", pwd=b"fixture-password"),
                                 b"verified quarterly workbook")

        message.Send.side_effect = check_send
        result = self.run_fixture(sql, outlook=outlook)
        message.Send.assert_called_once_with()
        message.Attachments.Add.assert_called_once()
        message.Display.assert_not_called()
        original.Forward.assert_called_once_with()
        self.assertEqual(result["result"]["mail"], "sent")
        self.assertEqual(result["result"]["database"], "verified")
        self.assertIsNone(sql.rows[0]["STD"])

    def test_retries_latest_pre_send_failure_from_retained_workbook_without_sql(self):
        from routine.vendor.fkp.domain import ValidationError

        sql = FixtureSql()
        outlook = Mock(spec=Outlook)
        outlook.prepare_forward.side_effect = ValidationError("Fixture sender unavailable")
        imported = self.run_fixture(sql, outlook=outlook, restart=False)
        self.assertEqual(imported["result"]["mail"], "failed")
        outlook.deliver.assert_not_called()
        outlook.prepare_forward.side_effect = None
        outlook.deliver.return_value = "sent"
        reference = MailRef("entry", "store", SUBJECT, BODY,
                            match_mail("quarterly_daily", SUBJECT, BODY, received_date="261109"))
        outlook.scan_workflow.return_value = [reference]
        self.source.unlink()
        service = FileWorkflowService(self.values, "quarterly_daily", outlook=outlook)
        with patch("routine.quarterly_daily.QuarterlyDatabase") as database:
            recovered, = service.poll()
            self.assertEqual(service.poll(), [])
            database.assert_not_called()
        outlook.deliver.assert_called_once()
        self.assertEqual(recovered["result"]["mail"], "sent")
        self.assertEqual(recovered["result"]["records"], 1)
        self.assertEqual((sql.commits, sql.inserts), (1, 1))

    def test_ambiguous_outlook_send_preserves_verified_import_without_replay(self):
        sql = FixtureSql()
        outlook = Mock()
        outlook.deliver.side_effect = OSError("Outlook outcome unavailable")
        result = self.run_fixture(sql, outlook=outlook)
        outlook.deliver.assert_called_once()
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["result"]["database"], "verified")
        self.assertEqual(result["result"]["mail"], "unknown")
        self.assertEqual((sql.commits, sql.inserts), (1, 1))

    def test_existing_other_month_scope_stops_before_write(self):
        sql = FixtureSql([{"Date_stamp": "2026-11-09", "Product": "FC", "Bucket": "WO1", "Month_n": "OCT-26"}])
        result = self.run_fixture(sql)
        self.assertEqual(result["status"], "failed")
        self.assertEqual((sql.commits, sql.inserts), (0, 0))
        self.assertEqual(sql.rows[0]["Month_n"], "OCT-26")

    def test_committed_but_unverified_job_is_not_replayed(self):
        sql = FixtureSql()
        sql.fail_readback = True
        outlook = Mock()
        result = self.run_fixture(sql, outlook=outlook)
        outlook.prepare_forward.assert_not_called()
        outlook.deliver.assert_not_called()
        self.assertEqual(result["status"], "failed")
        self.assertEqual(result["result"]["database"], "committed_unverified")
        self.assertEqual((sql.commits, sql.inserts), (1, 1))
