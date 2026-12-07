import os
import tempfile
import time
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Border, Color, Font, PatternFill, Side

from pinginator.models import PingResult
from pinginator.workbook_colorizer import (LEGEND, SCAN, WorkbookLockedError, WorkbookUpdateError,
                                           apply_color_plan, plan_color_update, summary_lines)
from pinginator.workbook_map import read_workbook_map

GREEN = PatternFill("solid", fgColor=Color(theme=9, tint=0.7999816888943144))
YELLOW = PatternFill("solid", fgColor="FFFFFF00")
RED_NEW = PatternFill("solid", fgColor="FFFF9999")
WHITE = PatternFill("solid", fgColor="FFFFFFFF")
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

GREEN_FILL = ("solid", ("theme", 9, 0.8))
YELLOW_FILL = ("solid", "FFFFFF00")
RED_FILL = ("solid", "FFFFC7CE")
NO_FILL = (None, "00000000")


def make_workbook(path: Path, legend: str | None = "old", not_tested: bool = True, rev_log: bool = True) -> None:
    """Mimics the HUT02 IP map layout (V1.2): versioned title, block headers, row-4 column headers, two blocks
    with white-filled description cells, legend in M/N, and a trailing "Rev Log" sheet with no IP column.

    legend: "old" (Pings correctly / Ping not conducted successfully), "new" (Reachable / ... ), or None.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "CRAHs"
    ws["A1"] = "HUT02 CRAH IP Map V1.2"
    ws["A3"] = "DATA HALL 1 - VLAN 40"
    ws["G3"] = "DATA HALL 2 - VLAN 60"
    for col, text in (("A", "CRAH IP Address"), ("B", "Description"), ("G", "CRAH IP Address"), ("H", "Description")):
        ws[f"{col}4"] = text
    rows = [("10.0.40.1", "CRAH 1", GREEN, "10.0.60.1", "CRAH 1", YELLOW),
            ("10.0.40.2", "CRAH 2", YELLOW, "10.0.60.2", "CRAH 2", None),
            ("10.0.40.3", "CRAH 3", WHITE, "see note", "", None)]      # explicit white = not tested
    for i, (ip1, d1, f1, ip2, d2, f2) in enumerate(rows, start=5):
        ws[f"A{i}"], ws[f"B{i}"], ws[f"G{i}"], ws[f"H{i}"] = ip1, d1, ip2, d2
        ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"].fill = ws[f"H{i}"].fill = WHITE
        if f1:
            ws[f"A{i}"].fill = f1
        if f2:
            ws[f"G{i}"].fill = f2
    ws["G6"].comment = Comment("Confirm the assignment.", "Engineer")
    ws["B5"].comment = Comment("From sheet NCA.01", "Engineer")
    if legend == "old":
        entries = [(GREEN, "Pings correctly"), (YELLOW, "Ping not conducted successfully")]
        if not_tested:
            entries.append((None, "Not tested yet"))
    elif legend in ("new", "v12"):
        red_label = "No Response" if legend == "new" else "Timed Out"
        entries = [(GREEN, "Reachable"), (YELLOW, "Intermittent Ping"), (RED_NEW, red_label), (None, "Not tested yet")]
    else:
        entries = []
    for i, (fill, label) in enumerate(entries, start=7):
        ws[f"M{i}"].border = BOX
        if fill:
            ws[f"M{i}"].fill = fill
        ws[f"N{i}"] = label
        ws[f"N{i}"].border = BOX
    other = wb.create_sheet("RTUs")
    other["A4"] = "IP Address"
    other["A5"] = "10.0.40.9"
    other["B5"] = "RTU-1"
    other["A5"].comment = Comment("Per Stetson", "Engineer")
    if rev_log:
        log = wb.create_sheet("Rev Log")
        log["A1"] = "Revision Log"
        log.merge_cells("A1:C1")
        log.append([])
        log.append(["Ver", "Date", "What was changed"])
        log.append([1, datetime(2026, 12, 4), "Initial extraction"])
        log.append([1.1, datetime(2026, 12, 7), "Added 6 more tabs"])
        log.append([1.2, datetime(2026, 12, 7), "Integrated with Pinginator"])
        for r in range(4, 7):
            log[f"A{r}"].number_format = "0.0"
            log[f"B{r}"].number_format = "mm-dd-yy"
            for col in "ABC":
                log[f"{col}{r}"].border = BOX
    wb.save(path)


def sheet_part(path, title):
    """Raw XML of the worksheet with this title (openpyxl writes sheetN.xml in tab order)."""
    with zipfile.ZipFile(path) as z:
        wb = load_workbook(path, read_only=True)
        try:
            index = wb.sheetnames.index(title) + 1
        finally:
            wb.close()
        return z.read(f"xl/worksheets/sheet{index}.xml")


def res(ip, ok, loop=1, status=None, attempts=None):
    return PingResult(loop, 1, ip, ip, ok, status or ("Reachable" if ok else "Timed Out"),
                      attempts or (1 if ok else 2), 1.0 if ok else None, datetime(2026, 12, 7, 12, 0, 0))


def fill_of(path, sheet, coord):
    wb = load_workbook(path)
    try:
        fg = wb[sheet][coord].fill.fgColor
        pattern = wb[sheet][coord].fill.fill_type
        return pattern, (fg.rgb if fg.type == "rgb" else ("theme", fg.theme, round(fg.tint, 2)))
    finally:
        wb.close()


def legend_of(path, sheet="CRAHs"):
    wb = load_workbook(path)
    try:
        ws = wb[sheet]
        out = []
        for r in range(7, 12):
            fg = ws[f"M{r}"].fill.fgColor
            fill = (ws[f"M{r}"].fill.fill_type, fg.rgb if fg.type == "rgb" else ("theme", fg.theme, round(fg.tint, 2)))
            out.append((ws[f"N{r}"].value, fill, ws[f"M{r}"].border.left.style))
        return out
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
        self.assertEqual({k: e.swatch for k, e in crahs.legend.items()},
                         {"old_reachable": "M7", "old_failed": "M8", "not_tested": "M9"})
        self.assertEqual(crahs.legend_style, "old")
        self.assertEqual(crahs.legend_conflicts, [])
        self.assertIsNone(wmap.sheet("RTUs").legend_style)
        self.assertEqual(wmap.total_ips, 6)

    def test_rev_log_sheet_has_no_ips(self):
        log = read_workbook_map(self.src).sheet("Rev Log")
        self.assertEqual(log.ip_cells, [])            # "1.1", "1.2" and dates are not IPs; no IP header anyway
        self.assertIsNone(log.legend_style)

    def test_rev_log_detected(self):
        log = read_workbook_map(self.src).rev_log
        self.assertEqual((log.sheet, log.header_row, log.ver_col, log.date_col, log.text_col),
                         ("Rev Log", 3, 1, 2, 3))
        self.assertEqual((log.last_row, log.next_row, log.last_version), (6, 7, 1.2))

    def test_no_rev_log(self):
        src = self.dir / "nolog.xlsx"
        make_workbook(src, rev_log=False)
        self.assertIsNone(read_workbook_map(src).rev_log)

    def test_new_legend_recognized(self):
        src = self.dir / "new.xlsx"
        make_workbook(src, legend="new")
        crahs = read_workbook_map(src).sheet("CRAHs")
        self.assertEqual(crahs.legend_style, "new")
        self.assertEqual(crahs.legend["no_response"].swatch, "M9")

    def test_v12_legend_needs_relabel_only(self):
        src = self.dir / "v12.xlsx"
        make_workbook(src, legend="v12")
        crahs = read_workbook_map(src).sheet("CRAHs")
        self.assertEqual(crahs.legend_style, "relabel")
        self.assertEqual(crahs.legend["timed_out"].text, "N9")

    def test_non_ip_text_in_ip_columns(self):
        wb = load_workbook(self.src)
        wb["CRAHs"]["B8"] = "Spare RIO (IP 1 of 2)"        # "IP" in a description column: still not an IP column
        wb["Rev Log"]["C6"] = "Integrated this IP list with Pinginator"
        wb.save(self.src)
        wmap = read_workbook_map(self.src)
        self.assertEqual(wmap.sheet("CRAHs").non_ip_cells, [("G7", "see note")])   # titles, headings excluded
        self.assertEqual(wmap.sheet("Rev Log").non_ip_cells, [])


class PlanTests(WorkbookTestBase):
    def test_states_and_changes(self):
        results = [res("10.0.40.1", True),                      # green -> green (no change)
                   res("10.0.40.2", True),                      # yellow -> green
                   res("10.0.40.3", False),                     # white -> red
                   res("10.0.60.1", True), res("10.0.60.1", False, loop=2),   # intermittent: yellow stays
                   res("10.0.40.9", False),                     # RTUs white -> red
                   res("192.0.2.1", True)]                      # not in workbook
        plan = plan_color_update(self.src, results)
        changes = {(c.sheet, c.coordinate): (c.old_state, c.new_state, c.reason) for c in plan.changes}
        self.assertEqual(changes, {("CRAHs", "A6"): ("yellow", "green", SCAN),
                                   ("CRAHs", "A7"): ("white", "red", SCAN),
                                   ("RTUs", "A5"): ("white", "red", SCAN)})
        self.assertEqual(plan.already_correct["CRAHs"], 2)
        self.assertEqual(plan.not_pinged, 1)                    # 10.0.60.2 left unchanged
        self.assertEqual(plan.not_in_workbook, ["192.0.2.1"])
        self.assertEqual(plan.legend_sheets, ["CRAHs"])
        self.assertTrue(any("Legend updated" in line for line in summary_lines(plan)))

    def test_legend_upgrade_without_results_relabels_old_yellow(self):
        plan = plan_color_update(self.src, [])
        changes = {(c.sheet, c.coordinate): (c.old_state, c.new_state, c.reason) for c in plan.changes}
        self.assertEqual(changes, {("CRAHs", "A6"): ("yellow", "red", LEGEND),
                                   ("CRAHs", "G5"): ("yellow", "red", LEGEND)})
        self.assertEqual(plan.relabeled, 2)
        self.assertTrue(plan.has_work)
        self.assertEqual(plan.log_entry_text(),
                         "Legend updated by Pinginator to Reachable / Intermittent Ping / No Response / "
                         "Not tested yet on 1 tab(s) (2 old yellow → red)")

    def test_new_legend_workbook_needs_no_upgrade(self):
        src = self.dir / "new.xlsx"
        make_workbook(src, legend="new")
        plan = plan_color_update(src, [])
        self.assertEqual(plan.legend_sheets, [])
        self.assertEqual(plan.changes, [])                  # yellow there means intermittent: left alone
        self.assertFalse(plan.has_work)

    def test_v12_legend_is_renamed_without_touching_cells(self):
        src = self.dir / "v12.xlsx"
        make_workbook(src, legend="v12")
        plan = plan_color_update(src, [])
        self.assertEqual(plan.legend_sheets, ["CRAHs"])
        self.assertEqual(plan.legend_old_sheets, [])
        self.assertEqual(plan.changes, [])                  # yellow means intermittent there: left alone
        self.assertTrue(plan.has_work)
        self.assertTrue(any('renamed "No Response"' in line for line in summary_lines(plan)))

    def test_reply_only_on_retry_is_yellow(self):
        plan = plan_color_update(self.src, [res("10.0.40.1", True, attempts=2),     # green -> yellow
                                            res("10.0.40.3", True)])                # white -> green
        changes = {c.coordinate: (c.old_state, c.new_state) for c in plan.changes if c.reason == SCAN}
        self.assertEqual(changes, {"A5": ("green", "yellow"), "A7": ("white", "green")})

    def test_pc_side_errors_leave_cells_unchanged(self):
        results = [res("10.0.40.1", False, status="General Failure", attempts=2),
                   res("10.0.40.2", False, status="Transmit Failed", attempts=2),
                   res("10.0.40.3", False, status="Error", attempts=2),
                   res("10.0.40.9", True),
                   # a mix: the PC-side failure is ignored, the real reply counts
                   res("10.0.60.2", False, status="General Failure"), res("10.0.60.2", True, loop=2)]
        plan = plan_color_update(self.src, results)
        scan = {c.coordinate: c.new_state for c in plan.changes if c.reason == SCAN}
        self.assertEqual(scan, {"A5": "green", "G6": "green"})       # RTUs!A5 and CRAHs!G6
        self.assertEqual(plan.local_error_ips, ["10.0.40.1", "10.0.40.2", "10.0.40.3"])
        self.assertEqual(plan.local_error_cells, 2)     # A6 is old yellow: the legend upgrade still makes it red
        self.assertEqual(plan.not_in_workbook, [])
        self.assertEqual(len(plan.warnings), 1)
        self.assertIn("problem on this PC", plan.warnings[0])
        self.assertTrue(any(line.startswith("Not updated, problem on this PC") for line in summary_lines(plan)))

    def test_nothing_replied_warning(self):
        ips = ["10.0.40.1", "10.0.40.2", "10.0.40.3", "10.0.60.1", "10.0.60.2"]
        plan = plan_color_update(self.src, [res(ip, False) for ip in ips])
        self.assertEqual(len(plan.warnings), 1)
        self.assertIn("Nothing replied", plan.warnings[0])
        self.assertIn("mark 5 cell(s) red", plan.warnings[0])
        # Fewer than 5 IPs, or any reply: no warning.
        self.assertEqual(plan_color_update(self.src, [res(ip, False) for ip in ips[:4]]).warnings, [])
        self.assertEqual(plan_color_update(self.src, [res(ip, False) for ip in ips[:4]]
                                           + [res(ips[4], True)]).warnings, [])

    def test_non_ip_cells_listed_in_summary(self):
        lines = summary_lines(plan_color_update(self.src, []))
        self.assertIn("Cells in IP columns that aren't plain IPs (left alone): 1 (CRAHs!G7 'see note')", lines)

    def test_refuses_to_overwrite_cells_in_legend_area(self):
        wb = load_workbook(self.src)
        wb["CRAHs"]["N10"] = "Checked by J.S."
        wb.save(self.src)
        with self.assertRaises(WorkbookUpdateError) as ctx:
            plan_color_update(self.src, [])
        self.assertIn("CRAHs!N10", str(ctx.exception))


class ApplyTests(WorkbookTestBase):
    RESULTS = [res("10.0.40.1", False), res("10.0.40.2", True), res("10.0.40.3", True), res("10.0.40.9", True)]

    def test_copy_changes_only_target_cells_and_upgrades_legend(self):
        before = self.src.read_bytes()
        plan = plan_color_update(self.src, self.RESULTS)
        out = self.dir / "IP Map_pinged.xlsx"
        result = apply_color_plan(plan, out, overwrite=False)

        self.assertEqual(self.src.read_bytes(), before, "source must not be modified")
        self.assertIsNone(result.backup)
        self.assertEqual(result.cells_changed, 5)              # 4 scan results + G5 relabeled
        self.assertEqual(result.legend_sheets, 1)
        self.assertEqual(fill_of(out, "CRAHs", "A5"), RED_FILL)     # failed
        self.assertEqual(fill_of(out, "CRAHs", "A6"), GREEN_FILL)
        self.assertEqual(fill_of(out, "CRAHs", "A7"), GREEN_FILL)
        self.assertEqual(fill_of(out, "RTUs", "A5"), GREEN_FILL)
        self.assertEqual(fill_of(out, "CRAHs", "G5"), RED_FILL)     # old yellow relabeled
        self.assertEqual(fill_of(out, "CRAHs", "G6"), fill_of(self.src, "CRAHs", "G6"))   # not pinged
        self.assertEqual(legend_of(out), [
            ("Reachable", GREEN_FILL, "thin"),
            ("Intermittent Ping", YELLOW_FILL, "thin"),
            ("No Response", RED_FILL, "thin"),
            ("Not tested yet", NO_FILL, "thin"),
            (None, NO_FILL, None),
        ])
        self.assertEqual(result.log_row, "Rev Log!7")
        self.assertEqual(fill_of(out, "CRAHs", "B6"), ("solid", "FFFFFFFF"), "description fill must be kept")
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

        # Upgraded file: nothing left to do, and intermittent now maps to yellow.
        self.assertFalse(plan_color_update(out, self.RESULTS).has_work)
        plan2 = plan_color_update(out, [res("10.0.40.3", True), res("10.0.40.3", False, loop=2)])
        self.assertEqual([(c.coordinate, c.new_state) for c in plan2.changes], [("A7", "yellow")])

    def test_two_row_legend_gains_not_tested_row(self):
        src = self.dir / "two_row.xlsx"
        make_workbook(src, not_tested=False)
        out = self.dir / "two_row_out.xlsx"
        apply_color_plan(plan_color_update(src, []), out, overwrite=False)
        self.assertEqual([row[0] for row in legend_of(out)],
                         ["Reachable", "Intermittent Ping", "No Response", "Not tested yet", None])
        self.assertEqual(legend_of(out)[3], ("Not tested yet", NO_FILL, "thin"))

    def test_overwrite_makes_backup(self):
        before = self.src.read_bytes()
        plan = plan_color_update(self.src, self.RESULTS)
        result = apply_color_plan(plan, self.src, overwrite=True)
        self.assertEqual(result.output, self.src)
        self.assertEqual(result.backup.name, "IP Map.bak.xlsx")
        self.assertEqual(result.backup.read_bytes(), before)
        self.assertEqual(fill_of(self.src, "CRAHs", "A5"), RED_FILL)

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

    def test_v12_label_rename_applied(self):
        src = self.dir / "v12.xlsx"
        make_workbook(src, legend="v12")
        out = self.dir / "v12_out.xlsx"
        result = apply_color_plan(plan_color_update(src, []), out, overwrite=False)
        self.assertEqual(result.cells_changed, 0)
        self.assertEqual(result.legend_sheets, 1)
        self.assertEqual(legend_of(out), [
            ("Reachable", GREEN_FILL, "thin"),
            ("Intermittent Ping", YELLOW_FILL, "thin"),
            ("No Response", ("solid", "FFFF9999"), "thin"),          # the workbook's own red swatch kept
            ("Not tested yet", NO_FILL, "thin"),
            (None, NO_FILL, None),
        ])
        self.assertEqual(fill_of(out, "CRAHs", "G5"), YELLOW_FILL)   # intermittent cells untouched
        self.assertFalse(plan_color_update(out, []).has_work)

    def test_new_legend_red_swatch_is_used(self):
        src = self.dir / "new.xlsx"
        make_workbook(src, legend="new")
        out = self.dir / "new_out.xlsx"
        apply_color_plan(plan_color_update(src, [res("10.0.40.3", False)]), out, overwrite=False)
        self.assertEqual(fill_of(out, "CRAHs", "A7"), ("solid", "FFFF9999"))   # the workbook's own red

    def test_workbook_without_legend_uses_standard_colors(self):
        src = self.dir / "nolegend.xlsx"
        make_workbook(src, legend=None)
        plan = plan_color_update(src, [res("10.0.40.3", True), res("10.0.40.9", False)])
        self.assertEqual(plan.legend_sheets, [])
        out = self.dir / "nolegend_out.xlsx"
        apply_color_plan(plan, out, overwrite=False)
        self.assertEqual(fill_of(out, "CRAHs", "A7"), ("solid", "FFC6EFCE"))
        self.assertEqual(fill_of(out, "RTUs", "A5"), RED_FILL)


class RevLogTests(WorkbookTestBase):
    RESULTS = [res("10.0.40.1", False), res("10.0.40.2", True), res("10.0.40.3", True), res("10.0.40.9", True)]
    DAY = date(2026, 12, 8)

    def log_rows(self, path, rows=range(4, 10)):
        wb = load_workbook(path)
        try:
            ws = wb["Rev Log"]
            return [(ws[f"A{r}"].value, ws[f"B{r}"].value, ws[f"C{r}"].value) for r in rows]
        finally:
            wb.close()

    def test_entry_added_after_last_row_with_same_formatting(self):
        out = self.dir / "out.xlsx"
        result = apply_color_plan(plan_color_update(self.src, self.RESULTS), out, overwrite=False, today=self.DAY)
        self.assertEqual(result.log_row, "Rev Log!7")
        rows = self.log_rows(out)
        self.assertEqual(rows[:3], self.log_rows(self.src)[:3], "existing entries must be unchanged")
        self.assertEqual(rows[3], (1.2, datetime(2026, 12, 8),
                                   "Ping colors updated by Pinginator: 3 → green, 1 → red; legend updated to "
                                   "Reachable / Intermittent Ping / No Response / Not tested yet on 1 tab(s) "
                                   "(1 old yellow → red)"))
        self.assertEqual(rows[4], (None, None, None))
        wb = load_workbook(out)
        ws = wb["Rev Log"]
        self.assertEqual(ws["A7"].number_format, "0.0")
        self.assertEqual(ws["B7"].number_format, "mm-dd-yy")
        self.assertEqual(ws["C7"].border.left.style, "thin")
        wb.close()

        # A second update goes on the next row.
        out2 = self.dir / "out2.xlsx"
        plan2 = plan_color_update(out, [res("10.0.40.1", True)])
        result2 = apply_color_plan(plan2, out2, overwrite=False, today=self.DAY)
        self.assertEqual(result2.log_row, "Rev Log!8")
        self.assertEqual(self.log_rows(out2)[4][2], "Ping colors updated by Pinginator: 1 → green")

    def test_opt_out_leaves_rev_log_untouched(self):
        out = self.dir / "out.xlsx"
        result = apply_color_plan(plan_color_update(self.src, self.RESULTS), out, overwrite=False, log_entry=False)
        self.assertIsNone(result.log_row)
        self.assertEqual(sheet_part(out, "Rev Log"), sheet_part(self.src, "Rev Log"))

    def test_preformatted_empty_rows_are_filled_in_order(self):
        wb = load_workbook(self.src)
        ws = wb["Rev Log"]
        for r in range(7, 31):                       # like V1.2: bordered, empty rows waiting for entries
            for col in "ABC":
                ws[f"{col}{r}"].border = BOX
        wb.save(self.src)
        out = self.dir / "out.xlsx"
        result = apply_color_plan(plan_color_update(self.src, self.RESULTS), out, overwrite=False, today=self.DAY)
        self.assertEqual(result.log_row, "Rev Log!7")
        self.assertEqual(self.log_rows(out, [7, 8])[1], (None, None, None))

    def test_text_dates_stay_text(self):
        wb = load_workbook(self.src)
        ws = wb["Rev Log"]
        for r in range(4, 7):
            ws[f"B{r}"].value = f"2026-12-0{r}"
            ws[f"B{r}"].number_format = "General"
        wb.save(self.src)
        out = self.dir / "out.xlsx"
        apply_color_plan(plan_color_update(self.src, self.RESULTS), out, overwrite=False, today=self.DAY)
        self.assertEqual(self.log_rows(out, [7])[0][1], "2026-12-08")

    def test_no_rev_log_tab(self):
        src = self.dir / "nolog.xlsx"
        make_workbook(src, rev_log=False)
        result = apply_color_plan(plan_color_update(src, self.RESULTS), self.dir / "out.xlsx", overwrite=False)
        self.assertIsNone(result.log_row)


if __name__ == "__main__":
    unittest.main()
