import logging
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

import order_automation as automation


class OrderAutomationTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.source_root = self.root / "source"
        self.target_root = self.root / "target"
        self.source_month = self.source_root / "26년주문서" / "7 월"
        self.source_month.mkdir(parents=True)

    def tearDown(self):
        self.temp_dir.cleanup()

    def make_config(self) -> automation.AutomationConfig:
        return automation.AutomationConfig(
            source_root=self.source_root,
            target_root=self.target_root,
            tracking_filename="tracking.xlsx",
            log_dir=self.root / "logs",
            lock_path=self.root / "automation.lock",
            vision_credentials="unused.json",
            gemini_api_key="fake-key",
            gemini_model="fake-model",
        )

    def make_logger(self) -> logging.Logger:
        logger = logging.getLogger(f"test.order_automation.{id(self)}")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())
        logger.propagate = False
        return logger

    def read_tracking_rows(self) -> tuple[list[str], dict[str, dict[str, object]]]:
        tracking_path = (
            self.target_root / "26년 주문서" / "7월" / "tracking.xlsx"
        )
        workbook = load_workbook(tracking_path)
        try:
            sheet = workbook.active
            headers = [sheet.cell(1, column).value for column in range(1, 6)]
            rows = {}
            for row in range(2, sheet.max_row + 1):
                folder = str(sheet.cell(row, automation.COL_FOLDER).value or "")
                rows[folder] = {
                    "time": str(sheet.cell(row, automation.COL_TIME).value or ""),
                    "ocr": str(sheet.cell(row, automation.COL_OCR).value or ""),
                    "status": str(sheet.cell(row, automation.COL_STATUS).value or ""),
                    "reason": str(sheet.cell(row, automation.COL_REASON).value or ""),
                    "wrap_ocr": bool(
                        sheet.cell(row, automation.COL_OCR).alignment.wrap_text
                    ),
                    "wrap_reason": bool(
                        sheet.cell(row, automation.COL_REASON).alignment.wrap_text
                    ),
                }
            self.assertEqual(sheet.max_column, 5)
            return headers, rows
        finally:
            workbook.close()

    def test_resolve_month_folders_ignores_whitespace(self):
        existing_target_month = self.target_root / "26년주문서" / "7 월"
        existing_target_month.mkdir(parents=True)

        source, target = automation.resolve_month_folders(
            self.source_root, self.target_root, date(2026, 7, 16)
        )

        self.assertEqual(source, self.source_month)
        self.assertEqual(target, existing_target_month)

    def test_next_month_includes_following_month_and_year_rollover(self):
        self.assertEqual(
            automation.next_month_date(date(2026, 7, 20)), date(2026, 8, 1)
        )
        self.assertEqual(
            automation.next_month_date(date(2026, 12, 15)), date(2027, 1, 1)
        )

        # setUp 연도 폴더명(26년주문서)과 동일하게 맞춤
        year_dir = self.source_root / "26년주문서"
        august = year_dir / "8월"
        august.mkdir(parents=True)
        (august / "8월주문").mkdir()
        (august / "8월주문" / "x.jpg").write_bytes(b"x")

        july_pairs = automation.resolve_work_months(
            self.source_root, self.target_root, date(2026, 7, 16)
        )
        self.assertEqual(len(july_pairs), 2)
        self.assertEqual(july_pairs[0][2], "26년 주문서/7월")
        self.assertEqual(july_pairs[1][2], "26년 주문서/8월")
        self.assertEqual(july_pairs[1][0], august)

        import shutil

        shutil.rmtree(august)
        only_july = automation.resolve_work_months(
            self.source_root, self.target_root, date(2026, 7, 16)
        )
        self.assertEqual(len(only_july), 1)

        dec = year_dir / "12월"
        jan = self.source_root / "27년주문서" / "1월"
        dec.mkdir(parents=True)
        jan.mkdir(parents=True)
        dec_pairs = automation.resolve_work_months(
            self.source_root, self.target_root, date(2026, 12, 10)
        )
        self.assertEqual(
            [label for _, _, label in dec_pairs],
            ["26년 주문서/12월", "27년 주문서/1월"],
        )

    def test_run_automation_processes_current_and_next_month(self):
        july_order = self.source_month / "7월주문"
        july_order.mkdir()
        (july_order / "a.jpg").write_bytes(b"a")

        august = self.source_root / "26년주문서" / "8월"
        aug_order = august / "8월주문"
        aug_order.mkdir(parents=True)
        (aug_order / "b.jpg").write_bytes(b"b")

        seen: list[str] = []

        def fake_ocr(_client, image_path: str) -> str:
            seen.append(Path(image_path).name)
            return f"OCR:{Path(image_path).name}"

        code = automation.run_automation(
            self.make_config(),
            current=date(2026, 7, 16),
            logger=self.make_logger(),
            client_factory=lambda _config: (object(), object()),
            ocr_func=fake_ocr,
            verify_func=lambda *_args: ("PASS", "fake-model"),
        )
        self.assertEqual(code, automation.EXIT_SUCCESS)
        self.assertEqual(sorted(seen), ["a.jpg", "b.jpg"])
        self.assertTrue(
            (self.target_root / "26년 주문서" / "7월" / "7월주문" / "a.jpg").is_file()
        )
        self.assertTrue(
            (self.target_root / "26년 주문서" / "8월" / "8월주문" / "b.jpg").is_file()
        )
        self.assertTrue(
            (self.target_root / "26년 주문서" / "8월" / "tracking.xlsx").is_file()
        )

    def test_tracking_workbook_migrates_legacy_and_saves_atomically(self):
        tracking_path = self.root / "tracking.xlsx"
        original = Workbook()
        sheet = original.active
        sheet.append([automation.HEADER_FOLDER, "AI 검증결과", "unexpected column"])
        sheet.append(["old folder", "ERROR\n날짜 확인", "x"])
        original.save(tracking_path)
        original.close()

        tracker = automation.TrackingWorkbook(tracking_path)
        tracker.add_pending("new folder")
        tracker.set_result(
            "new folder",
            ocr_text="OCR 본문",
            status="ERROR",
            reason="[날짜 확인] OCR 추출 텍스트 확인 필요",
        )
        tracker.save_atomic()

        workbook = load_workbook(tracking_path)
        try:
            sheet = workbook.active
            self.assertEqual(sheet.max_column, 5)
            self.assertEqual(sheet.cell(1, 1).value, automation.HEADER_TIME)
            self.assertEqual(sheet.cell(1, 2).value, automation.HEADER_FOLDER)
            self.assertEqual(sheet.cell(1, 3).value, automation.HEADER_OCR)
            self.assertEqual(sheet.cell(1, 4).value, automation.HEADER_STATUS)
            self.assertEqual(sheet.cell(1, 5).value, automation.HEADER_REASON)
            self.assertEqual(sheet.cell(2, 2).value, "old folder")
            self.assertEqual(sheet.cell(2, 4).value, "ERROR")
            self.assertIn("날짜 확인", str(sheet.cell(2, 5).value))
            self.assertEqual(sheet.cell(3, 2).value, "new folder")
            self.assertEqual(sheet.cell(3, 3).value, "OCR 본문")
            self.assertEqual(sheet.cell(3, 4).value, "ERROR")
            self.assertTrue(sheet.cell(3, 5).alignment.wrap_text)
            self.assertTrue(str(sheet.cell(3, 1).value))
        finally:
            workbook.close()

    def test_new_copy_five_column_atomic_save_aggregation_and_completed_skip(self):
        order = self.source_month / "신규 주문"
        nested = order / "nested"
        nested.mkdir(parents=True)
        (order / "a.JPG").write_bytes(b"fake-a")
        (nested / "b.jpeg").write_bytes(b"fake-b")
        (nested / "ignored.png").write_bytes(b"fake-png")
        calls: list[tuple[str, str]] = []

        def fake_ocr(_client, image_path: str) -> str:
            calls.append(("ocr", Path(image_path).name))
            return f"OCR:{Path(image_path).name}"

        def fake_verify(_client, _model: str, prompt: str) -> tuple[str, str]:
            filename = "b.jpeg" if "OCR:b.jpeg" in prompt else "a.JPG"
            calls.append(("verify", filename))
            result = (
                "ERROR - [오탈자] 확인 필요"
                if filename == "b.jpeg"
                else "PASS"
            )
            return result, "fake-model"

        exit_code = automation.run_automation(
            self.make_config(),
            current=date(2026, 7, 16),
            logger=self.make_logger(),
            client_factory=lambda _config: (object(), object()),
            ocr_func=fake_ocr,
            verify_func=fake_verify,
        )

        self.assertEqual(exit_code, automation.EXIT_SUCCESS)
        copied = self.target_root / "26년 주문서" / "7월" / "신규 주문"
        self.assertTrue((copied / "a.JPG").is_file())
        self.assertTrue((copied / "nested" / "b.jpeg").is_file())
        headers, rows = self.read_tracking_rows()
        self.assertEqual(
            headers,
            [
                automation.HEADER_TIME,
                automation.HEADER_FOLDER,
                automation.HEADER_OCR,
                automation.HEADER_STATUS,
                automation.HEADER_REASON,
            ],
        )
        row = rows["신규 주문"]
        self.assertTrue(row["time"])
        self.assertIn("OCR:a.JPG", row["ocr"])
        self.assertIn("OCR:b.jpeg", row["ocr"])
        self.assertEqual(row["status"], "ERROR")
        self.assertIn("[오탈자] 확인 필요", row["reason"])
        self.assertTrue(row["wrap_ocr"])
        self.assertTrue(row["wrap_reason"])

        calls.clear()

        def fail_if_initialized(_config):
            raise AssertionError("완료 재실행에서는 API 클라이언트를 만들면 안 됩니다.")

        rerun_code = automation.run_automation(
            self.make_config(),
            current=date(2026, 7, 16),
            logger=self.make_logger(),
            client_factory=fail_if_initialized,
            ocr_func=fake_ocr,
            verify_func=fake_verify,
        )

        self.assertEqual(rerun_code, automation.EXIT_SUCCESS)
        self.assertEqual(calls, [])

    def test_processing_failure_is_retried_on_next_run(self):
        order = self.source_month / "재시도 주문"
        order.mkdir()
        (order / "retry.jpg").write_bytes(b"fake")

        def failing_ocr(_client, _image_path: str) -> str:
            raise RuntimeError("temporary OCR failure")

        first_code = automation.run_automation(
            self.make_config(),
            current=date(2026, 7, 16),
            logger=self.make_logger(),
            client_factory=lambda _config: (object(), object()),
            ocr_func=failing_ocr,
            verify_func=lambda *_args: ("PASS", "fake-model"),
        )

        self.assertEqual(first_code, automation.EXIT_PARTIAL_FAILURE)
        _, first_rows = self.read_tracking_rows()
        self.assertEqual(first_rows["재시도 주문"]["status"], automation.RETRY_MARKER)
        self.assertIn("temporary OCR failure", first_rows["재시도 주문"]["reason"])

        retried: list[str] = []

        def successful_ocr(_client, image_path: str) -> str:
            retried.append(Path(image_path).name)
            return "recovered text"

        second_code = automation.run_automation(
            self.make_config(),
            current=date(2026, 7, 16),
            logger=self.make_logger(),
            client_factory=lambda _config: (object(), object()),
            ocr_func=successful_ocr,
            verify_func=lambda *_args: ("PASS", "fake-model"),
        )

        self.assertEqual(second_code, automation.EXIT_SUCCESS)
        self.assertEqual(retried, ["retry.jpg"])
        _, second_rows = self.read_tracking_rows()
        self.assertEqual(second_rows["재시도 주문"]["status"], "PASS")
        self.assertEqual(second_rows["재시도 주문"]["ocr"], "recovered text")
        self.assertEqual(second_rows["재시도 주문"]["reason"], "")

    def test_discover_jpegs_is_recursive_and_case_insensitive(self):
        folder = self.root / "images"
        nested = folder / "nested"
        nested.mkdir(parents=True)
        (folder / "z.JPEG").write_bytes(b"z")
        (nested / "a.jpg").write_bytes(b"a")
        (nested / "skip.png").write_bytes(b"x")

        discovered = automation.discover_jpeg_files(folder)

        self.assertEqual(
            [path.relative_to(folder).as_posix() for path in discovered],
            ["nested/a.jpg", "z.JPEG"],
        )

    def test_rewrite_verify_wording_avoids_document_term(self):
        from ocr_core import rewrite_verify_wording

        text = "ERROR - [날짜 확인] 문서에 기재된 날짜(2026.6.17)가 이전입니다."
        updated = rewrite_verify_wording(text)
        self.assertNotIn("문서에 기재된", updated)
        self.assertIn("OCR 추출 텍스트에 있는", updated)


if __name__ == "__main__":
    unittest.main()
