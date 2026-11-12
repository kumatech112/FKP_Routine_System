"""Regressions for Outlook's mislabeled local dates in Performance intake."""
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch
import tempfile
import unittest

from routine.files import find_archive
from routine.outlook import Outlook, performance_received_time
from routine.settings import default_settings, runtime_settings
from routine.vendor.fkp.domain import ValidationError
from routine.vendor.fkp.persistence import BANGKOK


class PerformanceReceivedTimeTests(unittest.TestCase):
    subject = "Report Daily Recovery Performance Nov'26 สำหรับสำนักกฎหมาย as of 05/11/2026"
    body = ("ข้อมูล Daily Recovery Performance report as of November 2026\n"
            "สามารถตรวจสอบข้อมูลได้จาก ไฟล์ที่วางใน KDE ค่ะ\n"
            "File Name: A10XX_Daily_Recovery_Performance_Nov26.zip.gpg")

    def mail(self, delivered=None):
        return SimpleNamespace(
            Class=43, EntryID="fixture-performance", Subject=self.subject, Body=self.body,
            UnRead=False, ReceivedTime=datetime(2026, 11, 6, 17, 9, 57, tzinfo=timezone.utc),
            Attachments=SimpleNamespace(Count=0),
            PropertyAccessor=SimpleNamespace(GetProperty=Mock(return_value=(
                delivered if delivered is not None else
                datetime(2026, 11, 6, 10, 9, 57, tzinfo=timezone.utc)))))

    def scan(self, mail, settings):
        items = SimpleNamespace(Count=1, Sort=lambda *args: None, Item=lambda _: mail)
        folder = SimpleNamespace(Items=items)
        folder.Folders = SimpleNamespace(Item=lambda _: folder)
        store = SimpleNamespace(DisplayName=settings["store_name"], StoreID="fixture-store",
                                GetRootFolder=lambda: folder, GetDefaultFolder=lambda _: folder)
        adapter = object.__new__(Outlook)
        adapter.session = SimpleNamespace(Stores=[store])
        with patch("routine.outlook.datetime") as clock:
            clock.now.return_value = datetime(2026, 11, 6, 18, tzinfo=BANGKOK)
            return adapter.scan(settings)

    def test_reported_mail_selects_nov6_transport_and_preserves_nov5_cutoff(self):
        with tempfile.TemporaryDirectory() as temp:
            values = default_settings()
            settings = runtime_settings(values, "performance")["scan"]
            settings["network_folder"] = temp
            source = Path(temp) / "261106_A1015_A1015_Daily_Recovery_Performance_Nov26.zip.gpg"
            source.touch()
            references = self.scan(self.mail(), settings)
            self.assertEqual(len(references), 1)
            match = references[0].match
            self.assertEqual(match["received_date"], "261106")
            self.assertEqual(match["mail_date"], "05112026")
            self.assertEqual(find_archive(settings, match, self.body), source)

    def test_lookback_uses_actual_delivery_instead_of_future_local_clock(self):
        settings = runtime_settings(default_settings(), "performance")["scan"]
        settings["received_within_hours"] = 0.5
        self.assertEqual(self.scan(self.mail(), settings), [])

    def test_utc_delivery_is_converted_once_across_bangkok_midnight(self):
        for delivered, expected in (
                (datetime(2026, 11, 6, 16, 59, 59), "2026-11-06T23:59:59+07:00"),
                (datetime(2026, 11, 6, 17), "2026-11-07T00:00:00+07:00"),
                (datetime(2026, 11, 6, 10, 9, 57,
                          tzinfo=timezone(timedelta(hours=7))), "2026-11-06T17:09:57+07:00")):
            with self.subTest(delivered=delivered):
                self.assertEqual(performance_received_time(self.mail(delivered)).isoformat(), expected)

    def test_unavailable_or_invalid_delivery_time_stops_without_guessing(self):
        for error in (RuntimeError("fixture MAPI access denied"), None):
            with self.subTest(error=error):
                mail = self.mail()
                mail.PropertyAccessor.GetProperty = Mock(side_effect=error, return_value="invalid")
                with self.assertRaisesRegex(ValidationError, "Performance") as raised:
                    performance_received_time(mail)
                self.assertIsNotNone(raised.exception.__cause__)

    def test_other_workflows_keep_existing_received_time_behavior(self):
        for task in ("payment_online", "customer_documents", "enforcement", "performance_success_rate"):
            with self.subTest(task=task):
                settings = runtime_settings(default_settings(), task)["scan"]
                mail = self.mail()
                mail.PropertyAccessor.GetProperty.side_effect = AssertionError("unrelated workflow")
                self.scan(mail, settings)
                mail.PropertyAccessor.GetProperty.assert_not_called()


if __name__ == "__main__":
    unittest.main()
