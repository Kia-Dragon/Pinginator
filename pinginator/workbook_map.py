"""Read an IP-map workbook: which cells hold IP addresses, and where the color legend is.

Layout this understands (and degrades gracefully from):
  * A header row near the top (within the first 15 rows) whose IP columns have
    "IP" as a word in the header text, e.g. "PLC IP Address", "Field Server IP".
  * Data rows below that header. Only cells whose whole value is an IP address count.
  * A legend: a colored swatch cell immediately left of each label.
      current style:  Reachable / Intermittent Ping / No Response / Not tested yet
      relabel style:  Reachable / Intermittent Ping / Timed Out / Not tested yet  (V1.2; only the label changes)
      old style:      Pings correctly / Ping not conducted successfully / Not tested yet

  * Optionally a revision-log tab (no IPs) with a header row such as
    "Ver | Date | What was changed"; Pinginator can add an entry there.

If a sheet has no recognizable IP header, every cell holding just an IP is used.
Reading only; this module never writes to the workbook.
"""

from __future__ import annotations

import ipaddress
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils import get_column_letter

HEADER_SCAN_ROWS = 15
_IP_HEADER_RE = re.compile(r"\bIP\b")

# Cell color states
GREEN, YELLOW, RED, WHITE = "green", "yellow", "red", "white"

# Legend entry kinds
REACHABLE, INTERMITTENT, NO_RESPONSE, NOT_TESTED = "reachable", "intermittent", "no_response", "not_tested"
TIMED_OUT = "timed_out"                                  # earlier label for the red row (V1.2)
OLD_REACHABLE, OLD_FAILED = "old_reachable", "old_failed"
LEGEND_LABELS = {
    "reachable": REACHABLE,
    "intermittent ping": INTERMITTENT,
    "no response": NO_RESPONSE,
    "timed out": TIMED_OUT,
    "not tested yet": NOT_TESTED,
    "pings correctly": OLD_REACHABLE,
    "ping not conducted successfully": OLD_FAILED,
}
# The current legend, top to bottom: (kind, label, swatch color)
NEW_LEGEND = (
    (REACHABLE, "Reachable", GREEN),
    (INTERMITTENT, "Intermittent Ping", YELLOW),
    (NO_RESPONSE, "No Response", RED),
    (NOT_TESTED, "Not tested yet", WHITE),
)
NO_RESPONSE_LABEL = "No Response"
LEGEND_ROWS = len(NEW_LEGEND)


@dataclass(frozen=True)
class LegendEntry:
    kind: str
    row: int
    swatch_col: int
    text_col: int

    @property
    def swatch(self) -> str:
        return f"{get_column_letter(self.swatch_col)}{self.row}"

    @property
    def text(self) -> str:
        return f"{get_column_letter(self.text_col)}{self.row}"


@dataclass(frozen=True)
class IpCell:
    sheet: str
    coordinate: str
    row: int
    column: int
    ip: str
    description: str


@dataclass
class SheetMap:
    name: str
    ip_cells: list[IpCell] = field(default_factory=list)
    legend: dict[str, LegendEntry] = field(default_factory=dict)   # kind -> entry
    legend_conflicts: list[str] = field(default_factory=list)      # non-legend cells in the 4-row legend area
    non_ip_cells: list[tuple[str, str]] = field(default_factory=list)   # (coord, text) in IP columns, not an IP

    @property
    def legend_style(self) -> str | None:
        """'old' (full upgrade), 'relabel' (only "Timed Out" -> "No Response"), 'new', or None (no legend)."""
        if OLD_REACHABLE in self.legend or OLD_FAILED in self.legend:
            return "old"
        if REACHABLE in self.legend:
            return "relabel" if TIMED_OUT in self.legend else "new"
        return None

    @property
    def legend_anchor(self) -> LegendEntry | None:
        """The green entry: top row of the legend."""
        return self.legend.get(REACHABLE) or self.legend.get(OLD_REACHABLE)


@dataclass(frozen=True)
class RevLog:
    """A revision-log table: header row with Date and change-description columns (Ver optional)."""
    sheet: str
    header_row: int
    date_col: int
    text_col: int
    ver_col: int | None
    last_row: int                    # last row holding an entry (== header_row when the log is empty)
    last_version: object = None      # value of the Ver column in that row, for display

    @property
    def next_row(self) -> int:
        return self.last_row + 1

    @property
    def has_entries(self) -> bool:
        return self.last_row > self.header_row

    def coord(self, col: int, row: int | None = None) -> str:
        return f"{get_column_letter(col)}{self.next_row if row is None else row}"


@dataclass
class WorkbookMap:
    path: Path
    sheets: list[SheetMap]
    rev_log: RevLog | None = None

    @property
    def total_ips(self) -> int:
        return sum(len(s.ip_cells) for s in self.sheets)

    def sheet(self, name: str) -> SheetMap:
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(name)


def normalize_ip(value) -> str | None:
    if not isinstance(value, str):
        return None
    try:
        return str(ipaddress.ip_address(value.strip()))
    except ValueError:
        return None


def _find_ip_columns(ws) -> dict[int, int]:
    """Return {column_index: header_row} for columns whose header mentions IP."""
    columns: dict[int, int] = {}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, HEADER_SCAN_ROWS)):
        for cell in row:
            if isinstance(cell.value, str) and _IP_HEADER_RE.search(cell.value) \
                    and normalize_ip(cell.value) is None and cell.column not in columns:
                columns[cell.column] = cell.row
    return columns


def _describe(ws, row: int, column: int) -> str:
    """First non-IP text to the right of the IP cell (e.g. the Description column)."""
    for col in range(column + 1, column + 5):
        value = ws.cell(row, col).value
        if value is None:
            continue
        text = str(value).strip()
        if text and normalize_ip(text) is None:
            return text
    return ""


def _read_legend(ws, sm: SheetMap, label_cells: list[tuple[str, int, int]]) -> None:
    """Pick the legend: labels in the same column as the green label, within the legend's rows."""
    anchor = next(((r, c) for kind, r, c in label_cells if kind in (REACHABLE, OLD_REACHABLE)), None)
    if anchor is None:
        return
    top, text_col = anchor
    for kind, r, c in label_cells:
        if c == text_col and top <= r < top + LEGEND_ROWS and kind not in sm.legend:
            sm.legend[kind] = LegendEntry(kind, r, c - 1, c)

    # The legend occupies LEGEND_ROWS rows x (swatch, label). Anything else there would be overwritten.
    merged = list(ws.merged_cells.ranges)
    for r in range(top, top + LEGEND_ROWS):
        for c in (text_col - 1, text_col):
            coord = f"{get_column_letter(c)}{r}"
            value = ws.cell(r, c).value
            is_label = isinstance(value, str) and value.strip().lower() in LEGEND_LABELS
            if (value is not None and str(value).strip() and not is_label) or any(coord in m for m in merged):
                sm.legend_conflicts.append(coord)


def _non_ip_after_header(ip_columns: dict[int, int], header_rows: dict[int, list[int]], ip_cells: list[IpCell],
                         candidates: list[tuple[int, int, str, str]]) -> list[tuple[str, str]]:
    """Text cells in columns holding IPs, below the real column header (the last "IP" row above the first IP).

    A title such as "Site IP Map" in A1 also mentions IP; block headings between it and the
    real header ("DATA HALL 1 - VLAN 40") must not be reported.
    """
    first_ip: dict[int, int] = {}
    for c in ip_cells:
        first_ip[c.column] = min(first_ip.get(c.column, c.row), c.row)
    start: dict[int, int] = {}
    for col, first_header in ip_columns.items():
        rows = [first_header] + header_rows.get(col, [])
        limit = first_ip.get(col)
        before = [r for r in rows if limit is None or r < limit]
        start[col] = max(before) if before else first_header
    # Only columns that really hold IPs: text such as "RIO (IP 1 of 2)" or "this IP list" in a
    # description or Rev Log column also mentions IP.
    return [(coord, text) for row, col, coord, text in candidates if col in first_ip and row > start[col]]


_REV_VER_HEADERS ={"ver", "version", "rev", "revision", "rev #", "rev no", "version #"}
_REV_TEXT_HEADERS = {"description", "notes", "comments", "comment", "details", "summary", "remarks"}


def _rev_header_kind(value) -> str | None:
    if not isinstance(value, str):
        return None
    text = value.strip().lower().rstrip(":.").strip()
    if text in _REV_VER_HEADERS:
        return "ver"
    if text.startswith("date"):
        return "date"
    if "change" in text or text in _REV_TEXT_HEADERS:
        return "text"
    return None


def _read_rev_log(ws) -> RevLog | None:
    """Find a revision-log header (Date + change description, Ver optional) in the first rows."""
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, HEADER_SCAN_ROWS)):
        cols: dict[str, int] = {}
        for cell in row:
            kind = _rev_header_kind(cell.value)
            if kind and kind not in cols:
                cols[kind] = cell.column
        if "date" not in cols or "text" not in cols:
            continue
        header = row[0].row
        watched = [c for c in (cols.get("ver"), cols["date"], cols["text"]) if c]
        last = header
        for r in range(header + 1, ws.max_row + 1):
            if any(ws.cell(r, c).value not in (None, "") for c in watched):
                last = r
        ver_col = cols.get("ver")
        last_version = ws.cell(last, ver_col).value if ver_col and last > header else None
        return RevLog(ws.title, header, cols["date"], cols["text"], ver_col, last, last_version)
    return None


def read_workbook_map(path: str | Path) -> WorkbookMap:
    from openpyxl import load_workbook

    path = Path(path)
    wb = load_workbook(path, data_only=True)
    try:
        sheets: list[SheetMap] = []
        rev_log: RevLog | None = None
        for ws in wb.worksheets:
            sm = SheetMap(ws.title)
            ip_columns = _find_ip_columns(ws)
            label_cells: list[tuple[str, int, int]] = []     # (kind, row, column of the label)
            header_rows: dict[int, list[int]] = {}           # later rows in an IP column that mention "IP"
            non_ip: list[tuple[int, int, str, str]] = []     # (row, col, coord, text)
            for row in ws.iter_rows():
                for cell in row:
                    value = cell.value
                    if isinstance(value, str) and cell.column > 1:
                        kind = LEGEND_LABELS.get(value.strip().lower())
                        if kind:
                            label_cells.append((kind, cell.row, cell.column))
                    ip = normalize_ip(value)
                    if ip is None:
                        header_row = ip_columns.get(cell.column)
                        if header_row is not None and cell.row > header_row and value is not None:
                            text = str(value).strip()
                            if _IP_HEADER_RE.search(text):
                                header_rows.setdefault(cell.column, []).append(cell.row)
                            elif text and text.lower() not in LEGEND_LABELS:
                                non_ip.append((cell.row, cell.column, cell.coordinate, text))
                        continue
                    if ip_columns:
                        header_row = ip_columns.get(cell.column)
                        if header_row is None or cell.row <= header_row:
                            continue
                    sm.ip_cells.append(IpCell(ws.title, cell.coordinate, cell.row, cell.column, ip,
                                              _describe(ws, cell.row, cell.column)))
            # Reading order: left block top-to-bottom, then right block.
            sm.ip_cells.sort(key=lambda c: (c.column, c.row))
            sm.non_ip_cells = _non_ip_after_header(ip_columns, header_rows, sm.ip_cells, non_ip)
            _read_legend(ws, sm, label_cells)
            if rev_log is None and not sm.ip_cells:
                rev_log = _read_rev_log(ws)
            sheets.append(sm)
        return WorkbookMap(path, sheets, rev_log)
    finally:
        wb.close()
