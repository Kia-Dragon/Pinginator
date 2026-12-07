"""Read an IP-map workbook: which cells hold IP addresses, and where the color legend is.

Layout this understands (and degrades gracefully from):
  * A header row near the top (within the first 15 rows) whose IP columns have
    "IP" as a word in the header text, e.g. "PLC IP Address", "Field Server IP".
  * Data rows below that header. Only cells whose whole value is an IP address count.
  * A legend: a colored swatch cell immediately left of the text
    "Pings correctly" / "Ping not conducted successfully" / "Not tested yet".

If a sheet has no recognizable IP header, every cell holding just an IP is used.
Reading only; this module never writes to the workbook.
"""

from __future__ import annotations

import ipaddress
import re
from dataclasses import dataclass, field
from pathlib import Path

HEADER_SCAN_ROWS = 15
_IP_HEADER_RE = re.compile(r"\bIP\b")

GREEN, YELLOW, WHITE = "green", "yellow", "white"
LEGEND_TEXT = {
    GREEN: ("pings correctly",),
    YELLOW: ("ping not conducted successfully",),
    WHITE: ("not tested yet",),
}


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
    legend: dict[str, str] = field(default_factory=dict)   # state -> swatch cell coordinate


@dataclass
class WorkbookMap:
    path: Path
    sheets: list[SheetMap]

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


def read_workbook_map(path: str | Path) -> WorkbookMap:
    from openpyxl import load_workbook

    path = Path(path)
    wb = load_workbook(path, data_only=True)
    try:
        sheets: list[SheetMap] = []
        for ws in wb.worksheets:
            sm = SheetMap(ws.title)
            ip_columns = _find_ip_columns(ws)
            for row in ws.iter_rows():
                for cell in row:
                    value = cell.value
                    if isinstance(value, str):
                        low = value.strip().lower()
                        for state, texts in LEGEND_TEXT.items():
                            if low in texts and cell.column > 1 and state not in sm.legend:
                                sm.legend[state] = ws.cell(cell.row, cell.column - 1).coordinate
                    ip = normalize_ip(value)
                    if ip is None:
                        continue
                    if ip_columns:
                        header_row = ip_columns.get(cell.column)
                        if header_row is None or cell.row <= header_row:
                            continue
                    sm.ip_cells.append(IpCell(ws.title, cell.coordinate, cell.row, cell.column, ip,
                                              _describe(ws, cell.row, cell.column)))
            # Reading order: left block top-to-bottom, then right block.
            sm.ip_cells.sort(key=lambda c: (c.column, c.row))
            sheets.append(sm)
        return WorkbookMap(path, sheets)
    finally:
        wb.close()
