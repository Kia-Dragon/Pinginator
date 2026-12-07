import csv
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path

from pinginator.models import PingResult, RunInfo
from pinginator.report import (ACCESSIBLE, INTERMITTENT, NOT_ACCESSIBLE, EXPORT_FORMATS,
                               compute_totals, export_report, summarize_targets)

T0 = datetime(2026, 12, 7, 9, 0, 0)


def result(loop, index, target, ok, attempts=1, ms=3.0):
    return PingResult(loop=loop, index=index, target=target, resolved_ip="10.0.0.1" if target != "ghost" else None,
                      reachable=ok, status="Reachable" if ok else ("DNS Failed" if target == "ghost" else "Timed Out"),
                      attempts=0 if target == "ghost" else attempts, response_ms=ms if ok else None,
                      timestamp=T0 + timedelta(seconds=10 * (loop * 3 + index)), detail="x")


RESULTS = [
    result(1, 1, "good", True), result(1, 2, "flaky", True, attempts=2), result(1, 3, "ghost", False),
    result(2, 1, "good", True, ms=0.0), result(2, 2, "flaky", False, attempts=2), result(2, 3, "ghost", False),
]
INFO = RunInfo(started=T0, ended=T0 + timedelta(minutes=1), timeout_ms=1000, loop_enabled=True,
               max_loops=5, retries=1, retry_delay_s=2.0, target_count=3, delays_used=[10, 10, 5],
               stop_reason="stopped")


class SummaryTests(unittest.TestCase):
    def test_categories(self):
        cats = {s.target: s.category for s in summarize_targets(RESULTS)}
        self.assertEqual(cats, {"good": ACCESSIBLE, "flaky": INTERMITTENT, "ghost": NOT_ACCESSIBLE})

    def test_totals(self):
        t = compute_totals(summarize_targets(RESULTS))
        self.assertEqual((t.accessible, t.intermittent, t.not_accessible, t.needed_retry), (1, 1, 1, 1))


class ExportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_all_formats_write(self):
        for fmt, spec in EXPORT_FORMATS.items():
            with self.subTest(fmt=fmt):
                path = self.dir / f"report{spec.extension}"
                export_report(fmt, path, RESULTS, INFO)
                self.assertGreater(path.stat().st_size, 0)

    def test_xlsx_contents(self):
        from openpyxl import load_workbook
        path = self.dir / "r.xlsx"
        export_report("XLSX", path, RESULTS, INFO)
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, ["Summary", "Per Target", "Raw Log"])     # 2 loops: per-ping log kept
        self.assertEqual(wb["Raw Log"].max_row, len(RESULTS) + 1)
        self.assertEqual(wb["Per Target"].max_row, 4)
        wb.close()

    def test_xlsx_single_pass_has_no_raw_log(self):
        from openpyxl import load_workbook
        single = [r for r in RESULTS if r.loop == 1]
        path = self.dir / "single.xlsx"
        export_report("XLSX", path, single, INFO)
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, ["Summary", "Per Target"])               # Raw Log would repeat Per Target
        self.assertEqual(wb["Per Target"].max_row, len(single) + 1)
        wb.close()
        # The CSV export still has every ping.
        csv_path = self.dir / "single.csv"
        export_report("CSV", csv_path, single, INFO)
        with open(csv_path, encoding="utf-8-sig", newline="") as fh:
            self.assertEqual(len(list(csv.reader(fh))), len(single) + 1)

    def test_csv_rows(self):
        path = self.dir / "r.csv"
        export_report("CSV", path, RESULTS, INFO)
        with open(path, encoding="utf-8-sig", newline="") as fh:
            rows = list(csv.reader(fh))
        self.assertEqual(len(rows), len(RESULTS) + 1)
        self.assertEqual(rows[0][0], "Loop")

    def test_sheet_and_description_columns(self):
        from dataclasses import replace
        from openpyxl import load_workbook
        tagged = [replace(r, sheet="Chillers", description=f"Device {r.target}") for r in RESULTS]
        for fmt, ext in (("XLSX", ".xlsx"), ("CSV", ".csv"), ("HTML", ".html"), ("TXT", ".txt")):
            path = self.dir / f"tagged{ext}"
            export_report(fmt, path, tagged, INFO)
            if fmt == "XLSX":
                wb = load_workbook(path)
                self.assertEqual([c.value for c in wb["Per Target"][1]][:3], ["Target", "Sheet", "Description"])
                self.assertEqual([c.value for c in wb["Per Target"][2]][:3], ["good", "Chillers", "Device good"])
                self.assertEqual([c.value for c in wb["Raw Log"][1]][2:5], ["Target", "Sheet", "Description"])
                raw_headers = [c.value for c in wb["Raw Log"][1]]
                self.assertEqual(raw_headers.index("Timestamp"), 10)               # shifted by 2 new columns
                self.assertIsInstance(wb["Raw Log"].cell(2, 11).value, datetime)
                self.assertEqual(wb["Raw Log"].cell(2, 11).number_format, "yyyy-mm-dd hh:mm:ss")
                wb.close()
            else:
                text = path.read_text(encoding="utf-8-sig")
                self.assertIn("Sheet", text, fmt)
                self.assertIn("Device flaky", text, fmt)

        # Without sheet headings: Description column but no Sheet column.
        path = self.dir / "plain.csv"
        export_report("CSV", path, [replace(r, description="x") for r in RESULTS], INFO)
        header = path.read_text(encoding="utf-8-sig").splitlines()[0]
        self.assertEqual(header.split(",")[2:4], ["Target", "Description"])

    def test_html_and_txt_mention_sections(self):
        for fmt, ext in (("HTML", ".html"), ("TXT", ".txt")):
            path = self.dir / f"r{ext}"
            export_report(fmt, path, RESULTS, INFO)
            text = path.read_text(encoding="utf-8").upper()
            for word in ("NOT ACCESSIBLE", "INTERMITTENT", "ACCESSIBLE", "CHANGED DURING RUN"):
                self.assertIn(word, text, f"{fmt} missing {word}")


if __name__ == "__main__":
    unittest.main()
