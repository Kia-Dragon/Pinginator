import os
import tempfile
import time
import unittest
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Color, Font, PatternFill

from pinginator.models import PingResult
from pinginator.workbook_colorizer import (WorkbookLockedError, WorkbookUpdateError, apply_color_plan,
                                           plan_color_update, summary_lines)
from pinginator.workbook_map import read_workbook_map

GREEN = PatternFill("solid", fgColor=Color(theme=9, tint=0.7999816888943144))
YELLOW = PatternFill("solid", fgColor="FFFFFF00")


def make_workbook(path: Path, legend: bool = True) -> None:
    """Mimics the HUT02 IP map layout: title, block headers, row-4 column headers, two blocks, legend in M/N."""
    wb = Workbook()
    ws = wb.active
    ws.title = "CRAHs"
    ws["A1"] = "HUT02 CRAH IP Map"
    ws["A3"] = "DATA HALL 1 - VLAN 40"
    ws["G3"] = "DATA HALL 2 - VLAN 60"
    for col, text in (("A", "CRAH IP Address"), ("B", "Description"), ("G", "CRAH IP Address"), ("H", "Description")):
        ws[f"{col}4"] = text
    rows = [("10.0.40.1", "CRAH 1", GREEN, "10.0.60.1", "CRAH 1", YELLOW),
            ("10.0.40.2", "CRAH 2", YELLOW, "10.0.60.2", "CRAH 2", None),
            ("10.0.40.3", "CRAH 3", None, "see note", "", None)]
    for i, (ip1, d1, f1, ip2, d2, f2) in enumerate(rows, start=5):
        ws[f"A{i}"], ws[f"B{i}"], ws[f"G{i}"], ws[f"H{i}"] = ip1, d1, ip2, d2
        ws[f"A{i}"].font = Font(bold=True)
        if f1:
            ws[f"A{i}"].fill = f1
        if f2:
            ws[f"G{i}"].fill = f2
    ws["G6"].comment = Comment("Confirm the assignment.", "Engineer")
    ws["B5"].comment = Comment("From sheet NCA.01", "Engineer")
    if legend:
        ws["M7"].fill = GREEN
        ws["N7"] = "Pings correctly"
        ws["M8"].fill = YELLOW
        ws["N8"] = "Ping not conducted successfully"
        ws["N9"] = "Not tested yet"
    other = wb.create_sheet("RTUs")
    other["A4"] = "IP Address"
    other["A5"] = "10.0.40.9"
    other["B5"] = "RTU-1"
    other["A5"].comment = Comment("Per Stetson", "Engineer")
    wb.save(path)


def res(ip, ok, loop=1):
    return PingResult(loop, 1, ip, ip, ok, "Reachable" if ok else "Timed Out", 1 if ok else 2,
                      1.0 if ok else None, datetime(2026, 12, 7, 12, 0, 0))


def fill_of(path, sheet, coord):
    wb = load_workbook(path)
    try:
        fg = wb[sheet][coord].fill.fgColor
        pattern = wb[sheet][coord].fill.fill_type
        return pattern, (fg.rgb if fg.type == "rgb" else ("theme", fg.theme, round(fg.tint, 2)))
    finally:
        wb.close()


class WorkbookTestBase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.src = self.dir / "IP Map.xlsx"
        make_workbook(self.src)

    def tearDown(self):
        self.tmp.cleanup()


class MapTests(WorkbookTestBase):
    def test_finds_ip_cells_legend_and_descriptions(self):
        wmap = read_workbook_map(self.src)
        crahs = wmap.sheet("CRAHs")
        self.assertEqual([c.coordinate for c in crahs.ip_cells], ["A5", "A6", "A7", "G5", "G6"])
        self.assertEqual(crahs.ip_cells[0].description, "CRAH 1")
        self.assertEqual(crahs.legend, {"green": "M7", "yellow": "M8", "white": "M9"})
        self.assertEqual(wmap.total_ips, 6)


class PlanTests(WorkbookTestBase):
    def test_states_and_changes(self):
        results = [res("10.0.40.1", True),                      # green -> green (no change)
                   res("10.0.40.2", True),                      # yellow -> green
                   res("10.0.40.3", False),                     # white -> yellow
                   res("10.0.60.1", True), res("10.0.60.1", False, loop=2),   # intermittent: yellow stays
                   res("10.0.40.9", False),                     # RTUs white -> yellow
                   res("192.0.2.1", True)]                      # not in workbook
        plan = plan_color_update(self.src, results)
        changes = {(c.sheet, c.coordinate): (c.old_state, c.new_state) for c in plan.changes}
        self.assertEqual(changes, {("CRAHs", "A6"): ("yellow", "green"),
                                   ("CRAHs", "A7"): ("white", "yellow"),
                                   ("RTUs", "A5"): ("white", "yellow")})
        self.assertEqual(plan.already_correct["CRAHs"], 2)
        self.assertEqual(plan.not_pinged, 1)                    # 10.0.60.2 left unchanged
        self.assertEqual(plan.not_in_workbook, ["192.0.2.1"])
        self.assertTrue(any("CRAHs" in line for line in summary_lines(plan)))


class ApplyTests(WorkbookTestBase):
    RESULTS = [res("10.0.40.1", False), res("10.0.40.2", True), res("10.0.40.3", True), res("10.0.40.9", True)]

    def test_copy_changes_only_target_cells(self):
        before = self.src.read_bytes()
        plan = plan_color_update(self.src, self.RESULTS)
        out = self.dir / "IP Map_pinged.xlsx"
        result = apply_color_plan(plan, out, overwrite=False)

        self.assertEqual(self.src.read_bytes(), before, "source must not be modified")
        self.assertIsNone(result.backup)
        self.assertEqual(result.cells_changed, 4)
        self.assertEqual(fill_of(out, "CRAHs", "A5"), ("solid", "FFFFFF00"))
        self.assertEqual(fill_of(out, "CRAHs", "A6"), ("solid", ("theme", 9, 0.8)))
        self.assertEqual(fill_of(out, "CRAHs", "A7"), ("solid", ("theme", 9, 0.8)))
        self.assertEqual(fill_of(out, "RTUs", "A5"), ("solid", ("theme", 9, 0.8)))
        self.assertEqual(fill_of(out, "CRAHs", "G6"), fill_of(self.src, "CRAHs", "G6"))   # not pinged
        wb = load_workbook(out)
        self.assertTrue(wb["CRAHs"]["A6"].font.bold, "font must be kept")
        self.assertEqual(wb["CRAHs"]["G6"].comment.text, "Confirm the assignment.")
        self.assertEqual(wb["RTUs"]["A5"].comment.text, "Per Stetson")
        wb.close()

        with zipfile.ZipFile(self.src) as a, zipfile.ZipFile(out) as b:
            self.assertEqual(a.namelist(), b.namelist())
            for name in a.namelist():
                if not (name.startswith("xl/worksheets/sheet") or name == "xl/styles.xml"):
                    self.assertEqual(a.read(name), b.read(name), name)
        self.assertEqual([p.name for p in self.dir.iterdir() if "pinginator-" in p.name], [], "temp file left behind")

    def test_overwrite_makes_backup(self):
        before = self.src.read_bytes()
        plan = plan_color_update(self.src, self.RESULTS)
        result = apply_color_plan(plan, self.src, overwrite=True)
        self.assertEqual(result.output, self.src)
        self.assertEqual(result.backup.name, "IP Map.bak.xlsx")
        self.assertEqual(result.backup.read_bytes(), before)
        self.assertEqual(fill_of(self.src, "CRAHs", "A5"), ("solid", "FFFFFF00"))

        # A second overwrite must not clobber the first backup.
        plan2 = plan_color_update(self.src, [res("10.0.40.1", True)])
        result2 = apply_color_plan(plan2, self.src, overwrite=True)
        self.assertNotEqual(result2.backup, result.backup)
        self.assertEqual(result.backup.read_bytes(), before)

    def test_refuses_when_open_in_excel(self):
        plan = plan_color_update(self.src, self.RESULTS)
        (self.dir / ("~$" + self.src.name)).write_bytes(b"lock")
        with self.assertRaises(WorkbookLockedError):
            apply_color_plan(plan, self.dir / "out.xlsx", overwrite=False)

    def test_refuses_if_changed_since_preview(self):
        plan = plan_color_update(self.src, self.RESULTS)
        time.sleep(0.05)
        make_workbook(self.src)
        os.utime(self.src, None)
        with self.assertRaises(WorkbookUpdateError):
            apply_color_plan(plan, self.dir / "out.xlsx", overwrite=False)

    def test_copy_mode_cannot_target_source(self):
        plan = plan_color_update(self.src, self.RESULTS)
        with self.assertRaises(WorkbookUpdateError):
            apply_color_plan(plan, self.src, overwrite=False)

    def test_workbook_without_legend_uses_standard_colors(self):
        src = self.dir / "nolegend.xlsx"
        make_workbook(src, legend=False)
        plan = plan_color_update(src, [res("10.0.40.3", True), res("10.0.40.9", False)])
        out = self.dir / "nolegend_out.xlsx"
        apply_color_plan(plan, out, overwrite=False)
        self.assertEqual(fill_of(out, "CRAHs", "A7"), ("solid", "FFC6EFCE"))
        self.assertEqual(fill_of(out, "RTUs", "A5"), ("solid", "FFFFFF00"))


if __name__ == "__main__":
    unittest.main()
