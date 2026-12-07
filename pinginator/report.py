"""Report generation: XLSX (default), CSV, HTML and TXT."""

from __future__ import annotations

import csv
import html
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

from .models import PingResult, RunInfo

ACCESSIBLE = "Accessible"
INTERMITTENT = "Intermittent"
NOT_ACCESSIBLE = "Not Accessible"
CATEGORY_ORDER = (NOT_ACCESSIBLE, INTERMITTENT, ACCESSIBLE)

TIME_FMT = "%Y-%m-%d %H:%M:%S"
STOP_REASONS = {
    "completed": "Completed",
    "stopped": "Stopped by user",
    "error": "Ended with an error",
    "running": "Still running when exported",
}
DEFINITIONS = (
    "Accessible = replied every time it was checked.",
    "Intermittent = replied some of the time (only possible when looping).",
    "Not Accessible = never replied (after 1 retry each time).",
)

_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


# --------------------------------------------------------------------------- #
# Aggregation
# --------------------------------------------------------------------------- #
@dataclass
class TargetSummary:
    target: str
    sheet: str = ""
    description: str = ""
    resolved_ip: str | None = None
    pings: int = 0
    replies: int = 0
    needed_retry: int = 0
    total_ms: float = 0.0
    timed: int = 0
    min_ms: float | None = None
    max_ms: float | None = None
    last_status: str = ""
    last_detail: str = ""
    last_checked: datetime | None = None

    @property
    def category(self) -> str:
        if self.pings and self.replies == self.pings:
            return ACCESSIBLE
        if self.replies == 0:
            return NOT_ACCESSIBLE
        return INTERMITTENT

    @property
    def avg_ms(self) -> float | None:
        return self.total_ms / self.timed if self.timed else None

    @property
    def reply_pct(self) -> float:
        return 100.0 * self.replies / self.pings if self.pings else 0.0


@dataclass
class Totals:
    targets: int
    accessible: int
    intermittent: int
    not_accessible: int
    pings: int
    replies: int
    needed_retry: int


def summarize_targets(results: Sequence[PingResult]) -> list[TargetSummary]:
    """One summary per target, in the order targets were first checked."""
    summaries: dict[str, TargetSummary] = {}
    for r in results:
        s = summaries.get(r.target)
        if s is None:
            s = summaries[r.target] = TargetSummary(r.target, sheet=r.sheet, description=r.description)
        s.sheet = s.sheet or r.sheet
        s.description = s.description or r.description
        s.pings += 1
        if r.resolved_ip:
            s.resolved_ip = r.resolved_ip
        if r.reachable:
            s.replies += 1
            if r.attempts > 1:
                s.needed_retry += 1
            if r.response_ms is not None:
                s.total_ms += r.response_ms
                s.timed += 1
                s.min_ms = r.response_ms if s.min_ms is None else min(s.min_ms, r.response_ms)
                s.max_ms = r.response_ms if s.max_ms is None else max(s.max_ms, r.response_ms)
        s.last_status = r.status
        s.last_detail = r.detail
        s.last_checked = r.timestamp
    return list(summaries.values())


def compute_totals(summaries: Sequence[TargetSummary]) -> Totals:
    cats = [s.category for s in summaries]
    return Totals(
        targets=len(summaries),
        accessible=cats.count(ACCESSIBLE),
        intermittent=cats.count(INTERMITTENT),
        not_accessible=cats.count(NOT_ACCESSIBLE),
        pings=sum(s.pings for s in summaries),
        replies=sum(s.replies for s in summaries),
        needed_retry=sum(s.needed_retry for s in summaries),
    )


# --------------------------------------------------------------------------- #
# Formatting helpers
# --------------------------------------------------------------------------- #
def fmt_ms(ms: float | None) -> str:
    if ms is None:
        return "—"
    if ms < 1:
        return "<1"
    return str(int(ms)) if float(ms).is_integer() else f"{ms:.1f}"


def _num(value: float | None) -> float | None:
    return None if value is None else round(value, 1)


def _pct(n: int, d: int) -> str:
    return f"{100 * n / d:.0f}%" if d else "0%"


def _fmt_seconds(value: float) -> str:
    return f"{int(value)} s" if float(value).is_integer() else f"{value:g} s"


def _clean(text: str) -> str:
    return _CONTROL_CHARS.sub("", text or "")


def _fmt_time(dt: datetime | None) -> str:
    return dt.strftime(TIME_FMT) if dt else ""


def _has_sheets(results: Sequence[PingResult]) -> bool:
    """The Sheet column is only included when the target list used sheet headings."""
    return any(r.sheet for r in results)


def _ident_headers(with_sheet: bool) -> list[str]:
    return ["Target"] + (["Sheet"] if with_sheet else []) + ["Description"]


def _ident_values(item, with_sheet: bool) -> list[str]:
    """Target / [Sheet] / Description for a PingResult or TargetSummary."""
    return [item.target] + ([item.sheet] if with_sheet else []) + [_clean(item.description)]


def run_info_rows(info: RunInfo, results: Sequence[PingResult]) -> list[tuple[str, str]]:
    delays: list[float] = []
    for d in info.delays_used:
        if d not in delays:
            delays.append(d)
    if not delays:
        delay_text = "n/a"
    elif len(delays) == 1:
        delay_text = _fmt_seconds(delays[0])
    else:
        delay_text = "changed during run: " + ", ".join(_fmt_seconds(d) for d in delays)

    loops_run = max((r.loop for r in results), default=0)
    mode = f"Loop continuously, max {info.max_loops} loops" if info.loop_enabled else "Single pass"
    return [
        ("Report generated", datetime.now().strftime(TIME_FMT)),
        ("Scan started", _fmt_time(info.started)),
        ("Scan ended", _fmt_time(info.ended) or "Still running"),
        ("Outcome", STOP_REASONS.get(info.stop_reason, info.stop_reason)),
        ("Targets in list", str(info.target_count)),
        ("Mode", mode),
        ("Loops run", f"{loops_run} of {info.max_loops}"),
        ("Delay between pings", delay_text),
        ("Ping timeout", f"{info.timeout_ms} ms"),
        ("Retries", f"{info.retries} ({_fmt_seconds(info.retry_delay_s)} after a failed ping)"),
        ("Ping results recorded", str(len(results))),
    ]


def default_report_name(extension: str, when: datetime | None = None) -> str:
    when = when or datetime.now()
    return f"pinginator_report_{when:%Y%m%d_%H%M%S}{extension}"


# --------------------------------------------------------------------------- #
# XLSX
# --------------------------------------------------------------------------- #
def write_xlsx(path: Path, results: Sequence[PingResult], info: RunInfo,
               summaries: Sequence[TargetSummary]) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise ImportError(
            "XLSX export needs the 'openpyxl' package.\n"
            "Install it with:  python -m pip install openpyxl"
        ) from exc

    green = PatternFill("solid", fgColor="C6EFCE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    bold = Font(bold=True)
    cat_fill = {ACCESSIBLE: green, INTERMITTENT: yellow, NOT_ACCESSIBLE: red}
    totals = compute_totals(summaries)

    def format_table(ws, date_col: int | None) -> None:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col_idx, column in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 2000)), start=1):
            width = max((len(str(c.value)) for c in column if c.value is not None), default=8)
            if col_idx == date_col:
                width = 19
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 8), 60)

    wb = Workbook()

    # Summary sheet
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Pinginator Report"
    ws["A1"].font = Font(bold=True, size=14)
    row = 3
    for label, value in run_info_rows(info, results):
        ws.cell(row, 1, label).font = bold
        ws.cell(row, 2, value)
        row += 1
    row += 1
    ws.cell(row, 1, "Results by target").font = Font(bold=True, size=12)
    row += 1
    for label, count in ((ACCESSIBLE, totals.accessible),
                         (INTERMITTENT, totals.intermittent),
                         (NOT_ACCESSIBLE, totals.not_accessible)):
        cell = ws.cell(row, 1, label)
        cell.font = bold
        cell.fill = cat_fill[label]
        ws.cell(row, 2, count)
        ws.cell(row, 3, _pct(count, totals.targets))
        row += 1
    ws.cell(row, 1, "Replies that needed a retry").font = bold
    ws.cell(row, 2, totals.needed_retry)
    row += 2
    for line in DEFINITIONS:
        ws.cell(row, 1, line).font = Font(italic=True, color="666666")
        row += 1
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 44
    ws.column_dimensions["C"].width = 10

    with_sheet = _has_sheets(results)

    # Per-target sheet
    ws2 = wb.create_sheet("Per Target")
    headers2 = _ident_headers(with_sheet) + [
        "Resolved IP", "Result", "Replies", "Pings", "% Replied", "Needed Retry",
        "Avg ms", "Min ms", "Max ms", "Last Status", "Last Detail", "Last Checked"]
    pct_col, checked_col = headers2.index("% Replied") + 1, headers2.index("Last Checked") + 1
    ws2.append(headers2)
    for s in summaries:
        ws2.append(_ident_values(s, with_sheet) + [
            s.resolved_ip or "", s.category, s.replies, s.pings, s.reply_pct / 100,
            s.needed_retry, _num(s.avg_ms), _num(s.min_ms), _num(s.max_ms),
            s.last_status, _clean(s.last_detail), s.last_checked])
        r = ws2.max_row
        for cell in ws2[r]:
            cell.fill = cat_fill[s.category]
        ws2.cell(r, pct_col).number_format = "0%"
        ws2.cell(r, checked_col).number_format = "yyyy-mm-dd hh:mm:ss"
    format_table(ws2, date_col=checked_col)

    # Raw log sheet: one row per ping. Only when the scan ran more than one loop; for a single
    # pass it would repeat Per Target row for row (the CSV export always has the full log).
    if len({r.loop for r in results}) > 1:
        _write_raw_log(wb, results, with_sheet, format_table, green, yellow, red)

    wb.save(path)


def _write_raw_log(wb, results: Sequence[PingResult], with_sheet: bool, format_table, green, yellow, red) -> None:
    ws3 = wb.create_sheet("Raw Log")
    headers3 = ["Loop", "#"] + _ident_headers(with_sheet) + [
        "Resolved IP", "Accessible", "Status", "Attempts", "Response ms", "Timestamp", "Detail"]
    time_col = headers3.index("Timestamp") + 1
    ws3.append(headers3)
    for res in results:
        ws3.append([res.loop, res.index] + _ident_values(res, with_sheet) + [
            res.resolved_ip or "", "Yes" if res.reachable else "No", res.status, res.attempts,
            _num(res.response_ms), res.timestamp, _clean(res.detail)])
        r = ws3.max_row
        fill = red if not res.reachable else (yellow if res.attempts > 1 else green)
        for cell in ws3[r]:
            cell.fill = fill
        ws3.cell(r, time_col).number_format = "yyyy-mm-dd hh:mm:ss"
    format_table(ws3, date_col=time_col)


# --------------------------------------------------------------------------- #
# CSV (raw log, opens directly in Excel)
# --------------------------------------------------------------------------- #
def write_csv(path: Path, results: Sequence[PingResult], info: RunInfo,
              summaries: Sequence[TargetSummary]) -> None:
    with_sheet = _has_sheets(results)
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["Loop", "#"] + _ident_headers(with_sheet) + [
            "Resolved IP", "Accessible", "Status", "Attempts", "Response ms", "Timestamp", "Detail"])
        for r in results:
            writer.writerow([r.loop, r.index] + _ident_values(r, with_sheet) + [
                r.resolved_ip or "", "Yes" if r.reachable else "No", r.status, r.attempts,
                "" if r.response_ms is None else _num(r.response_ms),
                _fmt_time(r.timestamp), _clean(r.detail)])


# --------------------------------------------------------------------------- #
# HTML
# --------------------------------------------------------------------------- #
_HTML_CSS = """
body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1f2328;background:#fff}
h1{margin:0 0 4px}h2{margin-top:28px;border-bottom:2px solid #ddd;padding-bottom:4px}
table{border-collapse:collapse;margin-top:8px;font-size:14px}
th,td{border:1px solid #d0d7de;padding:4px 10px;text-align:left}
thead th{background:#1f4e78;color:#fff}
table.info th{background:#f3f4f6;width:220px}
.cards{display:flex;gap:12px;flex-wrap:wrap;margin-top:16px}
.card{padding:12px 18px;border-radius:8px;min-width:140px}
.card .num{font-size:28px;font-weight:600}.card .lbl{font-size:13px}
.ok{background:#c6efce}.warn{background:#ffeb9c}.bad{background:#ffc7ce}
td.n{text-align:right}.muted{color:#666;font-size:13px}
details{margin-top:24px}summary{cursor:pointer;font-weight:600}
"""
_CAT_CLASS = {ACCESSIBLE: "ok", INTERMITTENT: "warn", NOT_ACCESSIBLE: "bad"}


def write_html(path: Path, results: Sequence[PingResult], info: RunInfo,
               summaries: Sequence[TargetSummary]) -> None:
    e = html.escape
    totals = compute_totals(summaries)
    out: list[str] = [
        "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1'>",
        "<title>Pinginator Report</title>",
        f"<style>{_HTML_CSS}</style></head><body>",
        "<h1>Pinginator Report</h1>",
        "<table class='info'>",
    ]
    out += [f"<tr><th>{e(k)}</th><td>{e(v)}</td></tr>" for k, v in run_info_rows(info, results)]
    out.append("</table><div class='cards'>")
    for label, count in ((ACCESSIBLE, totals.accessible), (INTERMITTENT, totals.intermittent),
                         (NOT_ACCESSIBLE, totals.not_accessible)):
        out.append(f"<div class='card {_CAT_CLASS[label]}'><div class='num'>{count}</div>"
                   f"<div class='lbl'>{e(label)} ({_pct(count, totals.targets)})</div></div>")
    out.append("</div>")
    out.append(f"<p class='muted'>{' '.join(e(d) for d in DEFINITIONS)} "
               f"Replies that needed a retry: {totals.needed_retry}.</p>")

    with_sheet = _has_sheets(results)
    ident_th = "".join(f"<th>{h}</th>" for h in _ident_headers(with_sheet))

    def ident_td(item) -> str:
        return "".join(f"<td>{e(v)}</td>" for v in _ident_values(item, with_sheet))

    for cat in CATEGORY_ORDER:
        members = [s for s in summaries if s.category == cat]
        if not members:
            continue
        out.append(f"<h2>{e(cat)} ({len(members)})</h2><table><thead><tr>{ident_th}"
                   "<th>Resolved IP</th><th>Replies / Pings</th><th>Needed Retry</th>"
                   "<th>Avg ms</th><th>Last Status</th><th>Last Checked</th></tr></thead><tbody>")
        for s in members:
            out.append(
                f"<tr class='{_CAT_CLASS[cat]}'>{ident_td(s)}<td>{e(s.resolved_ip or '—')}</td>"
                f"<td class='n'>{s.replies} / {s.pings}</td><td class='n'>{s.needed_retry}</td>"
                f"<td class='n'>{e(fmt_ms(s.avg_ms))}</td><td>{e(s.last_status)}</td>"
                f"<td>{e(_fmt_time(s.last_checked))}</td></tr>"
            )
        out.append("</tbody></table>")

    out.append(f"<details><summary>Raw log ({len(results)} results)</summary><table><thead><tr>"
               f"<th>Loop</th><th>#</th>{ident_th}<th>Resolved IP</th><th>Status</th>"
               "<th>Attempts</th><th>ms</th><th>Timestamp</th><th>Detail</th></tr></thead><tbody>")
    for r in results:
        cls = "bad" if not r.reachable else ("warn" if r.attempts > 1 else "ok")
        out.append(
            f"<tr class='{cls}'><td class='n'>{r.loop}</td><td class='n'>{r.index}</td>"
            f"{ident_td(r)}<td>{e(r.resolved_ip or '—')}</td><td>{e(r.status)}</td>"
            f"<td class='n'>{r.attempts}</td><td class='n'>{e(fmt_ms(r.response_ms))}</td>"
            f"<td>{e(_fmt_time(r.timestamp))}</td><td>{e(_clean(r.detail))}</td></tr>"
        )
    out.append("</tbody></table></details></body></html>")
    Path(path).write_text("\n".join(out), encoding="utf-8")


# --------------------------------------------------------------------------- #
# TXT
# --------------------------------------------------------------------------- #
def write_txt(path: Path, results: Sequence[PingResult], info: RunInfo,
              summaries: Sequence[TargetSummary]) -> None:
    totals = compute_totals(summaries)
    lines = ["PINGINATOR REPORT", "=" * 17, ""]
    rows = run_info_rows(info, results)
    width = max(len(k) for k, _ in rows)
    lines += [f"{k.ljust(width)} : {v}" for k, v in rows]
    lines += ["", "SUMMARY", "-" * 7]
    for label, count in ((ACCESSIBLE, totals.accessible), (INTERMITTENT, totals.intermittent),
                         (NOT_ACCESSIBLE, totals.not_accessible)):
        lines.append(f"{label.ljust(16)}: {count} ({_pct(count, totals.targets)})")
    lines.append(f"{'Needed a retry'.ljust(16)}: {totals.needed_retry}")
    lines += [""] + list(DEFINITIONS)

    with_sheet = _has_sheets(results)

    def short(text: str, limit: int = 40) -> str:
        text = text or "-"
        return text if len(text) <= limit else text[: limit - 1] + "…"

    for cat in CATEGORY_ORDER:
        members = [s for s in summaries if s.category == cat]
        if not members:
            continue
        lines += ["", f"{cat.upper()} ({len(members)})", "-" * (len(cat) + 4 + len(str(len(members))))]
        # Columns: Target, [Sheet], Description, Resolved IP (text, left-aligned), then the numbers.
        headers = _ident_headers(with_sheet) + ["Resolved IP"]
        rows = []
        for s in members:
            ident = _ident_values(s, with_sheet)
            rows.append([v or "-" for v in ident[:-1]] + [short(ident[-1]), s.resolved_ip or "-"])
        widths = [max(len(h), *(len(row[i]) for row in rows)) for i, h in enumerate(headers)]
        lines.append("  " + "  ".join(h.ljust(w) for h, w in zip(headers, widths))
                     + "  Replies  Avg ms  Last Status")
        for s, row in zip(members, rows):
            lines.append(
                "  " + "  ".join(v.ljust(w) for v, w in zip(row, widths))
                + f"  {f'{s.replies}/{s.pings}'.rjust(7)}  {fmt_ms(s.avg_ms).replace('—', '-').rjust(6)}  {s.last_status}"
            )
    Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")


# --------------------------------------------------------------------------- #
# Dispatcher
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class ExportFormat:
    extension: str
    description: str
    writer: Callable[[Path, Sequence[PingResult], RunInfo, Sequence[TargetSummary]], None]


EXPORT_FORMATS: dict[str, ExportFormat] = {
    "XLSX": ExportFormat(".xlsx", "Excel workbook", write_xlsx),
    "CSV": ExportFormat(".csv", "CSV (raw log)", write_csv),
    "HTML": ExportFormat(".html", "HTML report", write_html),
    "TXT": ExportFormat(".txt", "Text report", write_txt),
}


def export_report(fmt: str, path: str | Path, results: Sequence[PingResult], info: RunInfo) -> None:
    EXPORT_FORMATS[fmt].writer(Path(path), list(results), info, summarize_targets(results))
