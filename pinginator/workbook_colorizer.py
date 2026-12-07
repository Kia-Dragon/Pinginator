"""Update IP cell colors (and, when needed, the legend) in an existing .xlsx, changing nothing else.

Why not just use openpyxl to save?  openpyxl rebuilds the whole file, which
resets comment box sizes/positions and drops printer settings.  An .xlsx is a
zip of XML parts, so instead we:

  * point only the affected <c> cells at a different cell style (the "s" attribute),
  * for a legend upgrade, rewrite just the legend's swatch/label cells,
  * append any needed styles / fills to xl/styles.xml (existing entries untouched),
  * copy every other part of the package unchanged.

Colors:  Reachable = green (replied first time, every check),
         Intermittent Ping = yellow (needed the retry, or missed some loops),
         No Response = red (never replied).
         PC-side failures (General Failure / Transmit Failed / Error) never recolor a cell.
Legend upgrade: a sheet still using the old legend ("Pings correctly" /
"Ping not conducted successfully") gets the 4-row legend Reachable /
Intermittent Ping / No Response / Not tested yet, and its existing yellow IP
cells (old meaning: ping failed) become red.  A legend that says "Timed Out"
(V1.2) only has that label renamed to "No Response".

Rev Log: if the workbook has a revision-log tab (header "Ver | Date | What was
changed" or similar), one entry describing the update can be added to it.

Nothing is written until apply_color_plan() is called, and the result is written
to a temporary file, verified, and only then moved into place.
"""

from __future__ import annotations

import os
import posixpath
import re
import shutil
import uuid
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Sequence
from xml.sax.saxutils import escape as xml_escape

from openpyxl.utils import column_index_from_string, get_column_letter

from .models import PingResult
from .pinger import LOCAL_ERROR_STATUSES
from .report import summarize_targets
from .workbook_map import (GREEN, INTERMITTENT, NEW_LEGEND, NO_RESPONSE, NO_RESPONSE_LABEL, NOT_TESTED, OLD_FAILED,
                           OLD_REACHABLE, REACHABLE, RED, TIMED_OUT, WHITE, YELLOW, RevLog, SheetMap, WorkbookMap,
                           normalize_ip, read_workbook_map)

OTHER = "other color"
SCAN, LEGEND = "Scan result", "Legend update"     # why a cell changes

_DEFAULT_FILLS = {
    GREEN: '<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/>'
           '<bgColor indexed="64"/></patternFill></fill>',
    YELLOW: '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/>'
            '<bgColor indexed="64"/></patternFill></fill>',
    RED: '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/>'
         '<bgColor indexed="64"/></patternFill></fill>',
}
# Which legend swatch defines each color (first found wins).
_SWATCH_SOURCES = {GREEN: (REACHABLE, OLD_REACHABLE), YELLOW: (INTERMITTENT, OLD_FAILED),
                   RED: (NO_RESPONSE, TIMED_OUT)}

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

_FILLS_RE = re.compile(r"(<fills\b[^>]*>)(.*?)(</fills>)", re.S)
_CELLXFS_RE = re.compile(r"(<cellXfs\b[^>]*>)(.*?)(</cellXfs>)", re.S)
_XF_RE = re.compile(r"<xf\b[^>]*?/>|<xf\b[^>]*?>.*?</xf>", re.S)
_FILL_RE = re.compile(r"<fill\b[^>]*?/>|<fill\b[^>]*?>.*?</fill>", re.S)
_OPEN_TAG_RE = re.compile(r"^<[^>]*>")
_S_ATTR_RE = re.compile(r'(<c\b[^>]*?)\ss="\d+"')
_BUILTIN_DATE_FORMATS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))
_EXCEL_EPOCH = date(1899, 12, 30)


class WorkbookUpdateError(Exception):
    pass


class WorkbookLockedError(WorkbookUpdateError):
    pass


# --------------------------------------------------------------------------- #
# Small XML helpers (string level, so untouched markup stays byte-identical)
# --------------------------------------------------------------------------- #
def _get_attr(tag: str, name: str) -> str | None:
    m = re.search(r"\s" + re.escape(name) + r'="([^"]*)"', tag)
    return m.group(1) if m else None


def _set_attr(tag: str, name: str, value: str) -> str:
    pattern = re.compile(r"(\s" + re.escape(name) + r'=")[^"]*(")')
    if pattern.search(tag):
        return pattern.sub(lambda m: m.group(1) + value + m.group(2), tag, count=1)
    if tag.endswith("/>"):
        return tag[:-2].rstrip() + f' {name}="{value}"/>'
    return tag[:-1] + f' {name}="{value}">'


def _cell_element_re(coord: str) -> re.Pattern:
    """The whole <c> element (self-closing or with content) for one cell."""
    return re.compile(r'<c\b[^>]*?\sr="' + re.escape(coord) + r'"[^>]*?(?:/>|>.*?</c>)', re.S)


def _split_coord(coord: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", coord)
    return column_index_from_string(m.group(1)), int(m.group(2))


def _with_spans(row_tag: str, col: int) -> str:
    spans = _get_attr(row_tag, "spans")
    if spans and re.fullmatch(r"\d+:\d+", spans):
        lo, hi = (int(x) for x in spans.split(":"))
        if not lo <= col <= hi:
            return _set_attr(row_tag, "spans", f"{min(lo, col)}:{max(hi, col)}")
    return row_tag


def _expand_dimension(xml: str, col: int, row: int) -> str:
    m = re.search(r'<dimension\b[^>]*\sref="([A-Z]+\d+)(?::([A-Z]+\d+))?"', xml)
    if not m:
        return xml
    c1, r1 = _split_coord(m.group(1))
    c2, r2 = _split_coord(m.group(2) or m.group(1))
    new_ref = f"{get_column_letter(min(c1, col))}{min(r1, row)}:{get_column_letter(max(c2, col))}{max(r2, row)}"
    old_ref = m.group(1) + (":" + m.group(2) if m.group(2) else "")
    if new_ref == old_ref or new_ref == f"{m.group(1)}:{m.group(1)}":
        return xml
    return xml[:m.start(1)] + new_ref + xml[m.end(2) if m.group(2) else m.end(1):]


def _fill_key(fill_xml: str) -> tuple:
    """Comparable summary of a <fill>: pattern + foreground color (+ tint)."""
    m = re.search(r'patternType="([^"]*)"', fill_xml)
    pattern = m.group(1) if m else "none"
    if pattern == "none":
        return ("none",)
    fg = re.search(r"<fgColor\b([^>]*?)/?>", fill_xml)
    attrs = dict(re.findall(r'(\w+)="([^"]*)"', fg.group(1))) if fg else {}
    try:
        tint = round(float(attrs.get("tint", 0)), 2)
    except ValueError:
        tint = 0.0
    if "rgb" in attrs:
        color = ("rgb", attrs["rgb"].upper()[-6:])
    elif "theme" in attrs:
        color = ("theme", attrs["theme"])
    elif "indexed" in attrs:
        color = ("indexed", attrs["indexed"])
    else:
        color = ("auto",)
    return (pattern, color, tint)


def _is_white(key: tuple) -> bool:
    return key == ("none",) or key in {("solid", ("rgb", "FFFFFF"), 0.0), ("solid", ("theme", "0"), 0.0)}


# --------------------------------------------------------------------------- #
# Package access
# --------------------------------------------------------------------------- #
class _Package:
    def __init__(self, path: str | Path) -> None:
        self.path = Path(path)
        try:
            with zipfile.ZipFile(self.path) as z:
                self.infos = z.infolist()
                self.data = {info.filename: z.read(info.filename) for info in self.infos}
        except zipfile.BadZipFile as exc:
            raise WorkbookUpdateError(f"{self.path.name} is not a valid .xlsx file.") from exc

        workbook_part = self._office_document()
        rels = self._relationships(workbook_part)
        self.sheet_parts = self._sheets(workbook_part, rels)
        styles = [t for typ, t in rels.values() if typ.endswith("/styles")]
        if not styles:
            raise WorkbookUpdateError("The workbook has no styles part.")
        self.styles_part = styles[0]
        self.styles = self.data[self.styles_part].decode("utf-8")

        fills_m, xfs_m = _FILLS_RE.search(self.styles), _CELLXFS_RE.search(self.styles)
        if not fills_m or not xfs_m:
            raise WorkbookUpdateError("Unsupported styles.xml layout (no <fills> / <cellXfs>).")
        self.fills = _FILL_RE.findall(fills_m.group(2))
        self.xfs = _XF_RE.findall(xfs_m.group(2))
        self.new_fills: list[str] = []
        self.new_xfs: list[str] = []
        self._xf_cache: dict[tuple[int, int], int] = {}
        self._sheet_xml: dict[str, str] = {}
        self.modified_sheets: set[str] = set()

    # -- structure ---------------------------------------------------------
    def _office_document(self) -> str:
        root = ET.fromstring(self.data["_rels/.rels"])
        for rel in root.iter(f"{{{_NS_PKG}}}Relationship"):
            if rel.get("Type", "").endswith("/officeDocument"):
                return rel.get("Target").lstrip("/")
        raise WorkbookUpdateError("Could not find the workbook part.")

    def _relationships(self, part: str) -> dict[str, tuple[str, str]]:
        folder, name = posixpath.split(part)
        rels_name = posixpath.join(folder, "_rels", name + ".rels")
        root = ET.fromstring(self.data[rels_name])
        out = {}
        for rel in root.iter(f"{{{_NS_PKG}}}Relationship"):
            target = rel.get("Target", "")
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            out[rel.get("Id")] = (rel.get("Type", ""), target)
        return out

    def _sheets(self, workbook_part: str, rels) -> dict[str, str]:
        root = ET.fromstring(self.data[workbook_part])
        sheets = root.find(f"{{{_NS_MAIN}}}sheets")
        if sheets is None:
            raise WorkbookUpdateError("Unsupported workbook format (strict OOXML is not supported).")
        out = {}
        for sheet in sheets:
            rid = sheet.get(f"{{{_NS_REL}}}id")
            if rid in rels:
                out[sheet.get("name")] = rels[rid][1]
        return out

    # -- cells and styles ----------------------------------------------------
    def _sheet(self, sheet: str) -> str:
        if sheet not in self._sheet_xml:
            if sheet not in self.sheet_parts:
                raise WorkbookUpdateError(f"Sheet '{sheet}' not found in workbook.")
            self._sheet_xml[sheet] = self.data[self.sheet_parts[sheet]].decode("utf-8")
        return self._sheet_xml[sheet]

    def _cell_tag(self, sheet: str, coord: str) -> re.Match | None:
        return re.search(r'<c\b[^>]*?\sr="' + re.escape(coord) + r'"[^>]*>', self._sheet(sheet))

    def cell_style(self, sheet: str, coord: str, default: int | None = None) -> int:
        m = self._cell_tag(sheet, coord)
        if m is None:
            if default is not None:
                return default
            raise WorkbookUpdateError(f"Cell {sheet}!{coord} was not found in the file.")
        s = _get_attr(m.group(0), "s")
        return int(s) if s else 0

    def _all_xfs(self) -> list[str]:
        return self.xfs + self.new_xfs

    def fill_id_of_xf(self, xf_index: int) -> int:
        tag = _OPEN_TAG_RE.match(self._all_xfs()[xf_index]).group(0)
        value = _get_attr(tag, "fillId")
        return int(value) if value else 0

    def fill_xml(self, fill_id: int) -> str:
        return (self.fills + self.new_fills)[fill_id]

    def cell_fill_key(self, sheet: str, coord: str) -> tuple:
        return _fill_key(self.fill_xml(self.fill_id_of_xf(self.cell_style(sheet, coord, default=0))))

    def add_fill(self, fill_xml: str) -> int:
        self.new_fills.append(fill_xml)
        return len(self.fills) + len(self.new_fills) - 1

    def xf_with_fill(self, xf_index: int, fill_id: int) -> int:
        key = (xf_index, fill_id)
        if key in self._xf_cache:
            return self._xf_cache[key]
        xf = self._all_xfs()[xf_index]
        open_tag = _OPEN_TAG_RE.match(xf).group(0)
        new_open = _set_attr(_set_attr(open_tag, "fillId", str(fill_id)), "applyFill", "1")
        new_xf = new_open + xf[len(open_tag):]
        if new_xf == xf:
            result = xf_index
        elif new_xf in self._all_xfs():
            result = self._all_xfs().index(new_xf)
        else:
            self.new_xfs.append(new_xf)
            result = len(self._all_xfs()) - 1
        self._xf_cache[key] = result
        return result

    def set_cell_style(self, sheet: str, coord: str, xf_index: int) -> None:
        m = self._cell_tag(sheet, coord)
        if m is None:
            raise WorkbookUpdateError(f"Cell {sheet}!{coord} was not found in the file.")
        xml = self._sheet(sheet)
        self._sheet_xml[sheet] = xml[:m.start()] + _set_attr(m.group(0), "s", str(xf_index)) + xml[m.end():]
        self.modified_sheets.add(sheet)

    def cell_payload(self, sheet: str, coord: str) -> tuple[str | None, str] | None:
        """(type attribute, inner XML) of a cell's value, for copying it verbatim; None if empty/missing."""
        m = _cell_element_re(coord).search(self._sheet(sheet))
        if m is None or m.group(0).endswith("/>"):
            return None
        open_tag = _OPEN_TAG_RE.match(m.group(0)).group(0)
        inner = m.group(0)[len(open_tag):-len("</c>")]
        if "<f" in inner:                       # formulas: not copied
            return None
        return _get_attr(open_tag, "t"), inner

    def is_date_style(self, xf_index: int) -> bool:
        tag = _OPEN_TAG_RE.match(self._all_xfs()[xf_index]).group(0)
        fmt_id = int(_get_attr(tag, "numFmtId") or 0)
        if fmt_id in _BUILTIN_DATE_FORMATS:
            return True
        m = re.search(r'<numFmt\b[^>]*\snumFmtId="%d"[^>]*\sformatCode="([^"]*)"' % fmt_id, self.styles)
        if not m:
            return False
        code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", m.group(1)).lower()
        return bool(re.search(r"[dmy]", code))

    def put_cell(self, sheet: str, coord: str, xf_index: int, text: str | None = None, *,
                 number: float | None = None, raw: tuple[str | None, str] | None = None) -> None:
        """Write (replace or create) a cell with a style and an optional value:
        inline ``text``, a ``number``, or a ``raw`` (type, inner XML) value copied from another cell."""
        col, row = _split_coord(coord)
        if text is not None:
            new = f'<c r="{coord}" s="{xf_index}" t="inlineStr"><is><t>{xml_escape(text)}</t></is></c>'
        elif number is not None:
            new = f'<c r="{coord}" s="{xf_index}"><v>{number!r}</v></c>'
        elif raw is not None:
            t_attr = f' t="{raw[0]}"' if raw[0] else ""
            new = f'<c r="{coord}" s="{xf_index}"{t_attr}>{raw[1]}</c>'
        else:
            new = f'<c r="{coord}" s="{xf_index}"/>'
        xml = self._sheet(sheet)
        m = _cell_element_re(coord).search(xml)
        if m:
            xml = xml[:m.start()] + new + xml[m.end():]
        else:
            rm = re.search(r'<row\b[^>]*?\sr="%d"[^>]*?(/?)>' % row, xml)
            if rm and rm.group(1) == "/":                     # empty self-closing row
                open_tag = _with_spans(rm.group(0)[:-2].rstrip() + ">", col)
                xml = xml[:rm.start()] + open_tag + new + "</row>" + xml[rm.end():]
            elif rm:
                end = xml.index("</row>", rm.end())
                insert_at = end
                for cm in re.finditer(r'<c\b[^>]*?\sr="([A-Z]+)\d+"', xml[rm.end():end]):
                    if column_index_from_string(cm.group(1)) > col:
                        insert_at = rm.end() + cm.start()
                        break
                xml = (xml[:rm.start()] + _with_spans(rm.group(0), col) + xml[rm.end():insert_at]
                       + new + xml[insert_at:])
            else:                                              # no such row yet
                pos = None
                for rr in re.finditer(r'<row\b[^>]*?\sr="(\d+)"', xml):
                    if int(rr.group(1)) > row:
                        pos = rr.start()
                        break
                if pos is None:
                    if "</sheetData>" not in xml:
                        raise WorkbookUpdateError(f"Unsupported sheet layout in '{sheet}'.")
                    pos = xml.index("</sheetData>")
                xml = xml[:pos] + f'<row r="{row}">{new}</row>' + xml[pos:]
        self._sheet_xml[sheet] = _expand_dimension(xml, col, row)
        self.modified_sheets.add(sheet)

    # -- output --------------------------------------------------------------
    def _new_styles(self) -> str:
        styles = self.styles
        if self.new_fills:
            m = _FILLS_RE.search(styles)
            open_tag = _set_attr(m.group(1), "count", str(len(self.fills) + len(self.new_fills)))
            styles = styles[:m.start()] + open_tag + m.group(2) + "".join(self.new_fills) + m.group(3) + styles[m.end():]
        if self.new_xfs:
            m = _CELLXFS_RE.search(styles)
            open_tag = _set_attr(m.group(1), "count", str(len(self.xfs) + len(self.new_xfs)))
            styles = styles[:m.start()] + open_tag + m.group(2) + "".join(self.new_xfs) + m.group(3) + styles[m.end():]
        return styles

    def changed_parts(self) -> dict[str, bytes]:
        parts = {self.sheet_parts[s]: self._sheet_xml[s].encode("utf-8") for s in self.modified_sheets}
        if self.new_fills or self.new_xfs:
            parts[self.styles_part] = self._new_styles().encode("utf-8")
        return parts

    def save(self, out_path: Path) -> None:
        replaced = self.changed_parts()
        with zipfile.ZipFile(out_path, "w") as z:
            for info in self.infos:
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zi.create_system = info.create_system
                z.writestr(zi, replaced.get(info.filename, self.data[info.filename]))


# --------------------------------------------------------------------------- #
# Planning (read only)
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class CellChange:
    sheet: str
    coordinate: str
    ip: str
    description: str
    old_state: str
    new_state: str
    reason: str = SCAN


@dataclass
class ColorPlan:
    workbook: Path
    changes: list[CellChange]
    already_correct: Counter = field(default_factory=Counter)   # sheet -> count
    not_pinged: int = 0
    not_in_workbook: list[str] = field(default_factory=list)
    sheet_order: list[str] = field(default_factory=list)
    legend_found: dict[str, bool] = field(default_factory=dict)
    legend_sheets: list[str] = field(default_factory=list)       # sheets whose legend will be upgraded
    source_stamp: tuple[int, int] = (0, 0)                       # (mtime_ns, size) at preview time
    scanned: bool = True                                         # False: legend upgrade only, no results
    rev_log: RevLog | None = None                                # where a log entry can be added
    legend_old_sheets: list[str] = field(default_factory=list)   # subset of legend_sheets: full 4-row rewrite
    local_error_ips: list[str] = field(default_factory=list)     # only PC-side errors: left unchanged
    local_error_cells: int = 0
    non_ip_cells: list[str] = field(default_factory=list)        # "Sheet!G7 'see note'"
    warnings: list[str] = field(default_factory=list)            # shown prominently before Apply

    @property
    def has_work(self) -> bool:
        return bool(self.changes or self.legend_sheets)

    def log_entry_text(self) -> str:
        """The 'What was changed' text for a Rev Log entry describing this update."""
        counts = Counter(c.new_state for c in self.changes if c.reason == SCAN)
        scan = ", ".join(f"{counts[s]} → {s}" for s in (GREEN, YELLOW, RED) if counts[s])
        legend = ""
        if self.legend_sheets:
            legend = (f"to {' / '.join(label for _, label, _ in NEW_LEGEND)} "
                      f"on {len(self.legend_sheets)} tab(s)")
            if self.relabeled:
                legend += f" ({self.relabeled} old yellow → red)"
        if scan:
            return f"Ping colors updated by Pinginator: {scan}" + (f"; legend updated {legend}" if legend else "")
        return f"Legend updated by Pinginator {legend}" if legend else "Ping colors updated by Pinginator"

    @property
    def relabeled(self) -> int:
        return sum(1 for c in self.changes if c.reason == LEGEND)

    def by_sheet(self) -> dict[str, Counter]:
        out: dict[str, Counter] = {}
        for ch in self.changes:
            out.setdefault(ch.sheet, Counter())[(ch.old_state, ch.new_state, ch.reason)] += 1
        return out


def _stamp(path: Path) -> tuple[int, int]:
    st = path.stat()
    return (st.st_mtime_ns, st.st_size)


def _palette_fill_ids(pkg: _Package, wmap: WorkbookMap) -> dict[str, int]:
    """Fill ids of the legend swatches for green / yellow / red, where present."""
    found: dict[str, int] = {}
    for state, kinds in _SWATCH_SOURCES.items():
        for kind in kinds:
            for sm in wmap.sheets:
                entry = sm.legend.get(kind)
                if state in found or entry is None:
                    continue
                try:
                    fill_id = pkg.fill_id_of_xf(pkg.cell_style(sm.name, entry.swatch))
                except (WorkbookUpdateError, IndexError):
                    continue
                if _fill_key(pkg.fill_xml(fill_id)) != ("none",):
                    found[state] = fill_id
    return found


def _palette_keys(pkg: _Package, fill_ids: dict[str, int]) -> dict[str, tuple]:
    return {state: _fill_key(pkg.fill_xml(fill_ids[state])) if state in fill_ids else _fill_key(_DEFAULT_FILLS[state])
            for state in (GREEN, YELLOW, RED)}


def _state_of(key: tuple, palette: dict[str, tuple]) -> str:
    for state, pkey in palette.items():
        if key == pkey:
            return state
    return WHITE if _is_white(key) else OTHER


def classify_results(results: Sequence[PingResult]) -> tuple[dict[str, str], list[str]]:
    """IP -> desired color, plus the IPs whose only results were PC-side errors (to be left unchanged).

    green  = replied first time on every check
    yellow = replied, but needed the retry at least once or missed some loops
    red    = never replied (No Response)
    General Failure / Transmit Failed / Error results are ignored: they say nothing about the target.
    """
    usable = [r for r in results if r.status not in LOCAL_ERROR_STATUSES]
    out: dict[str, str] = {}
    for s in summarize_targets(usable):
        ip = normalize_ip(s.target)
        if ip is None:
            continue
        if s.replies == 0:
            out[ip] = RED
        elif s.replies == s.pings and s.needed_retry == 0:
            out[ip] = GREEN
        else:
            out[ip] = YELLOW
    local_only: list[str] = []
    for s in summarize_targets([r for r in results if r.status in LOCAL_ERROR_STATUSES]):
        ip = normalize_ip(s.target)
        if ip is not None and ip not in out and ip not in local_only:
            local_only.append(ip)
    return out, local_only


def desired_states(results: Sequence[PingResult]) -> dict[str, str]:
    return classify_results(results)[0]


def _legend_conflict_error(sheets: Sequence[SheetMap]) -> WorkbookUpdateError | None:
    cells = [f"{sm.name}!{c}" for sm in sheets for c in sm.legend_conflicts]
    if not cells:
        return None
    return WorkbookUpdateError(
        "The legend can't be updated because these cells, where the new legend rows go, aren't empty:\n\n"
        + "\n".join(cells[:12]) + ("\n…" if len(cells) > 12 else "")
        + "\n\nMove or clear them and try again.")


def plan_color_update(workbook: str | Path, results: Sequence[PingResult]) -> ColorPlan:
    path = Path(workbook)
    wmap = read_workbook_map(path)
    pkg = _Package(path)
    fill_ids = _palette_fill_ids(pkg, wmap)
    palette = _palette_keys(pkg, fill_ids)
    wanted, local_only = classify_results(results)
    local_set = set(local_only)

    upgrade = [sm for sm in wmap.sheets if sm.legend_style == "old"]
    error = _legend_conflict_error(upgrade)
    if error:
        raise error
    legend_sheets = [sm.name for sm in wmap.sheets if sm.legend_style in ("old", "relabel")]

    plan = ColorPlan(workbook=path, changes=[], sheet_order=[s.name for s in wmap.sheets],
                     legend_found={state: state in fill_ids for state in (GREEN, YELLOW, RED)},
                     legend_sheets=legend_sheets, legend_old_sheets=[sm.name for sm in upgrade],
                     source_stamp=_stamp(path), scanned=bool(results), rev_log=wmap.rev_log)
    found: set[str] = set()
    for sm in wmap.sheets:
        relabel_yellow = sm.legend_style == "old"
        plan.non_ip_cells.extend(f"{sm.name}!{coord} '{text[:40]}'" for coord, text in sm.non_ip_cells)
        for cell in sm.ip_cells:
            current = _state_of(pkg.cell_fill_key(sm.name, cell.coordinate), palette)
            want, reason = wanted.get(cell.ip), SCAN
            if want is None:
                if relabel_yellow and current == YELLOW:
                    want, reason = RED, LEGEND      # old "Ping not conducted successfully" = No Response
                    if cell.ip in local_set:
                        found.add(cell.ip)          # still report the PC-side error
                elif cell.ip in local_set:
                    plan.local_error_cells += 1     # PC-side error only: left exactly as it is
                    found.add(cell.ip)
                    continue
                else:
                    plan.not_pinged += 1            # left exactly as it is
                    continue
            else:
                found.add(cell.ip)
            if current == want:
                plan.already_correct[sm.name] += 1
            else:
                plan.changes.append(CellChange(sm.name, cell.coordinate, cell.ip, cell.description,
                                               current, want, reason))
    plan.not_in_workbook = [ip for ip in list(wanted) + local_only if ip not in found]
    plan.local_error_ips = [ip for ip in local_only if ip in found]
    plan.warnings = _warnings(results, wanted, found, plan)
    return plan


def _warnings(results: Sequence[PingResult], wanted: dict[str, str], found: set[str], plan: ColorPlan) -> list[str]:
    out = []
    local = sum(1 for r in results if r.status in LOCAL_ERROR_STATUSES)
    if local and local * 2 >= len(results):
        out.append(f"{local} of {len(results)} pings failed because of a problem on this PC (General Failure / "
                   "Transmit Failed / Error). Those IPs are left unchanged. Check this PC's network "
                   "connection and run the scan again.")
    pinged = [wanted[ip] for ip in found if ip in wanted]
    if len(pinged) >= 5 and all(state == RED for state in pinged):
        to_red = sum(1 for c in plan.changes if c.reason == SCAN and c.new_state == RED)
        out.append(f"Nothing replied in this run ({len(pinged)} workbook IPs pinged). Is this PC on the right "
                   f"network/VLAN or VPN? Applying will mark {to_red} cell(s) red (No Response).")
    return out


def _shown(items: Sequence[str], limit: int = 8) -> str:
    return ", ".join(items[:limit]) + (" …" if len(items) > limit else "")


def summary_lines(plan: ColorPlan) -> list[str]:
    lines = []
    if plan.legend_sheets:
        lines.append(f"Legend updated on {len(plan.legend_sheets)} tab(s) to: "
                     + " / ".join(label for _, label, _ in NEW_LEGEND))
        renamed = len(plan.legend_sheets) - len(plan.legend_old_sheets)
        if renamed:
            lines.append(f"Label \"Timed Out\" renamed \"{NO_RESPONSE_LABEL}\" on {renamed} tab(s); "
                         "cell colors stay as they are")
        if plan.legend_old_sheets:
            lines.append(f"Existing yellow IP cells changed to red (old \"Ping not conducted successfully\" "
                         f"= {NO_RESPONSE_LABEL}): {plan.relabeled}")
    by_sheet = plan.by_sheet()
    for sheet in plan.sheet_order:
        counter = by_sheet.get(sheet)
        correct = plan.already_correct.get(sheet, 0)
        if not counter and not correct:
            continue
        parts = ([f"{n} {old} → {new}" + (" (legend update)" if reason == LEGEND else "")
                  for (old, new, reason), n in sorted(counter.items())] if counter else ["no changes"])
        tail = f"   ({correct} already correct)" if correct else ""
        lines.append(f"{sheet}: {', '.join(parts)}{tail}")
    if plan.scanned:
        lines.append(f"Not pinged in this run (left unchanged): {plan.not_pinged}")
    else:
        lines.append(f"No scan results used — other IP cells left unchanged: {plan.not_pinged}")
    if plan.local_error_ips:
        lines.append(f"Not updated, problem on this PC (General Failure / Transmit Failed / Error): "
                     f"{len(plan.local_error_ips)} IP(s) ({_shown(plan.local_error_ips)})")
    if plan.not_in_workbook:
        lines.append(f"Pinged but not found in this workbook: {len(plan.not_in_workbook)} "
                     f"({_shown(plan.not_in_workbook)})")
    if plan.non_ip_cells:
        lines.append(f"Cells in IP columns that aren't plain IPs (left alone): {len(plan.non_ip_cells)} "
                     f"({_shown(plan.non_ip_cells, 5)})")
    used = {c.new_state for c in plan.changes} | ({GREEN, YELLOW, RED} if plan.legend_old_sheets else set())
    missing = [s for s, ok in plan.legend_found.items() if not ok and s in used
               and not (s == RED and plan.legend_old_sheets)]      # the upgrade adds the red swatch itself
    if missing:
        lines.append(f"Note: no legend swatch found for {', '.join(missing)}; a standard color will be used.")
    return lines


# --------------------------------------------------------------------------- #
# Applying (writes)
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class ApplyResult:
    output: Path
    backup: Path | None
    cells_changed: int
    legend_sheets: int = 0
    log_row: str | None = None          # e.g. "Rev Log!7" when a revision-log entry was added


def lock_file_for(path: Path) -> Path | None:
    """Excel creates '~$<name>' next to a workbook it has open."""
    for name in ("~$" + path.name, "~$" + path.name[2:]):
        candidate = path.with_name(name)
        if candidate.exists():
            return candidate
    return None


def _check_not_locked(path: Path) -> None:
    lock = lock_file_for(path)
    if lock is not None:
        raise WorkbookLockedError(
            f"{path.name} appears to be open in Excel. Close it and try again.\n\n"
            f"(If Excel is already closed, delete the hidden file {lock.name} in that folder.)")


def default_copy_path(source: Path, when: datetime | None = None) -> Path:
    when = when or datetime.now()
    candidate = source.with_name(f"{source.stem}_pinged_{when:%Y-%m-%d}{source.suffix}")
    if candidate.exists():
        candidate = source.with_name(f"{source.stem}_pinged_{when:%Y-%m-%d_%H%M%S}{source.suffix}")
    return candidate


def backup_path_for(source: Path, when: datetime | None = None) -> Path:
    candidate = source.with_name(f"{source.stem}.bak{source.suffix}")
    if candidate.exists():
        when = when or datetime.now()
        candidate = source.with_name(f"{source.stem}.bak-{when:%Y%m%d-%H%M%S}{source.suffix}")
    return candidate


def _rewrite_legend(pkg: _Package, sm: SheetMap, fill_ids: dict[str, int]) -> dict[str, tuple[str | None, str | None]]:
    """Replace an old legend with the 4-row legend. Returns {coord: (expected text, expected color)}."""
    anchor = sm.legend_anchor
    swatch_xf = pkg.cell_style(sm.name, anchor.swatch)
    text_xf = pkg.cell_style(sm.name, anchor.text)
    not_tested = sm.legend.get(NOT_TESTED)
    if not_tested:     # keep its own look (no fill, its alignment)
        nt_swatch_xf = pkg.cell_style(sm.name, not_tested.swatch, default=-1)
        if nt_swatch_xf == -1:
            nt_swatch_xf = pkg.xf_with_fill(swatch_xf, 0)
        nt_text_xf = pkg.cell_style(sm.name, not_tested.text)
    else:              # same borders as the other rows, no fill
        nt_swatch_xf, nt_text_xf = pkg.xf_with_fill(swatch_xf, 0), text_xf

    expected: dict[str, tuple[str | None, str | None]] = {}
    for i, (kind, label, color) in enumerate(NEW_LEGEND):
        row = anchor.row + i
        swatch = f"{get_column_letter(anchor.swatch_col)}{row}"
        text = f"{get_column_letter(anchor.text_col)}{row}"
        if kind == NOT_TESTED:
            sx, tx = nt_swatch_xf, nt_text_xf
        else:
            sx, tx = pkg.xf_with_fill(swatch_xf, fill_ids[color]), text_xf
        pkg.put_cell(sm.name, swatch, sx)
        pkg.put_cell(sm.name, text, tx, text=label)
        expected[swatch] = (None, color)
        expected[text] = (label, None)
    return expected


def _rename_legend_label(pkg: _Package, sm: SheetMap) -> dict[str, tuple[str | None, str | None]]:
    """'Timed Out' -> 'No Response' in place (same cell style); nothing else on the sheet changes."""
    entry = sm.legend[TIMED_OUT]
    pkg.put_cell(sm.name, entry.text, pkg.cell_style(sm.name, entry.text), text=NO_RESPONSE_LABEL)
    return {entry.text: (NO_RESPONSE_LABEL, None)}


def _write_log_entry(pkg: _Package, log: RevLog, text: str, today: date) -> dict[str, object]:
    """Add one row to the revision log. Returns {coord: expected value as openpyxl reads it}."""
    def style_for(col: int) -> int:
        # Same look as the previous entry; else whatever the (pre-formatted) target cell has.
        if log.has_entries:
            xf = pkg.cell_style(log.sheet, log.coord(col, log.last_row), default=-1)
            if xf != -1:
                return xf
        return pkg.cell_style(log.sheet, log.coord(col), default=0)

    expected: dict[str, object] = {}
    if log.ver_col and log.has_entries:
        payload = pkg.cell_payload(log.sheet, log.coord(log.ver_col, log.last_row))
        if payload is not None:                                   # same version as the latest entry
            pkg.put_cell(log.sheet, log.coord(log.ver_col), style_for(log.ver_col), raw=payload)
            expected[log.coord(log.ver_col)] = ("same as", log.coord(log.ver_col, log.last_row))

    date_xf = style_for(log.date_col)
    if pkg.is_date_style(date_xf):
        pkg.put_cell(log.sheet, log.coord(log.date_col), date_xf, number=(today - _EXCEL_EPOCH).days)
        expected[log.coord(log.date_col)] = datetime(today.year, today.month, today.day)
    else:
        pkg.put_cell(log.sheet, log.coord(log.date_col), date_xf, text=today.isoformat())
        expected[log.coord(log.date_col)] = today.isoformat()

    pkg.put_cell(log.sheet, log.coord(log.text_col), style_for(log.text_col), text=text)
    expected[log.coord(log.text_col)] = text
    return expected


def _normalize_sheet(xml: str, drop_cells: set[str]) -> str:
    """Sheet XML minus things a color/legend update may legitimately change."""
    for coord in drop_cells:
        xml = _cell_element_re(coord).sub("", xml)
    xml = _S_ATTR_RE.sub(r"\1", xml)
    xml = re.sub(r'(<row\b[^>]*?)\sspans="[^"]*"', r"\1", xml)
    xml = re.sub(r"<dimension\b[^>]*/>", "", xml)
    xml = re.sub(r"<row\b[^>]*?/>", "", xml)
    return re.sub(r"<row\b[^>]*?></row>", "", xml)


def _verify(src: Path, tmp: Path, plan: ColorPlan, palette: dict[str, tuple], changed_parts: set[str],
            legend_expected: dict[str, dict[str, tuple[str | None, str | None]]],
            log_sheet: str | None = None, log_expected: dict[str, object] | None = None) -> None:
    from openpyxl import load_workbook

    log_expected = log_expected or {}
    before, after = _Package(src), _Package(tmp)
    if [i.filename for i in before.infos] != [i.filename for i in after.infos]:
        raise WorkbookUpdateError("Verification failed: the file's parts changed.")
    for name, data in before.data.items():
        if name not in changed_parts and after.data[name] != data:
            raise WorkbookUpdateError(f"Verification failed: {name} changed unexpectedly.")
    for sheet in before.sheet_parts:
        if before.sheet_parts[sheet] in changed_parts:
            drop = set(legend_expected.get(sheet, {})) | (set(log_expected) if sheet == log_sheet else set())
            if _normalize_sheet(before._sheet(sheet), drop) != _normalize_sheet(after._sheet(sheet), drop):
                raise WorkbookUpdateError(f"Verification failed: sheet '{sheet}' content changed.")
    for ch in plan.changes:
        if _state_of(after.cell_fill_key(ch.sheet, ch.coordinate), palette) != ch.new_state:
            raise WorkbookUpdateError(f"Verification failed: {ch.sheet}!{ch.coordinate} is not {ch.new_state}.")

    wanted = {(s, coord) for s, cells in legend_expected.items() for coord in cells}
    if log_sheet:
        wanted |= {(log_sheet, coord) for coord in log_expected}
        wanted |= {(log_sheet, v[1]) for v in log_expected.values() if isinstance(v, tuple)}

    def comments_and_values(path: Path):
        wb = load_workbook(path)
        try:
            comments = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.comment)
            return comments, {(s, coord): wb[s][coord].value for s, coord in wanted}
        finally:
            wb.close()

    comments_before, _ = comments_and_values(src)
    comments_after, values = comments_and_values(tmp)
    if comments_before != comments_after:
        raise WorkbookUpdateError("Verification failed: cell comments were not preserved.")
    for sheet, cells in legend_expected.items():
        for coord, (text, color) in cells.items():
            if text is not None and values[(sheet, coord)] != text:
                raise WorkbookUpdateError(f"Verification failed: legend {sheet}!{coord} is not '{text}'.")
            if color is not None and _state_of(after.cell_fill_key(sheet, coord), palette) != color:
                raise WorkbookUpdateError(f"Verification failed: legend {sheet}!{coord} is not {color}.")
    for coord, want in log_expected.items():
        if isinstance(want, tuple):                       # ("same as", other coord)
            want = values[(log_sheet, want[1])]
        if values[(log_sheet, coord)] != want:
            raise WorkbookUpdateError(f"Verification failed: Rev Log {log_sheet}!{coord} was not written correctly.")


def apply_color_plan(plan: ColorPlan, output: str | Path, *, overwrite: bool, log_entry: bool = True,
                     today: date | None = None) -> ApplyResult:
    """Write the colors (and legend). ``overwrite`` replaces the source after a backup; otherwise ``output`` is new.

    ``log_entry``: also add a row to the workbook's revision-log tab, if it has one.
    """
    src = Path(plan.workbook)
    out = src if overwrite else Path(output)
    if not overwrite and out.resolve() == src.resolve():
        raise WorkbookUpdateError("To write over the original workbook, choose the 'Overwrite the original' option.")
    _check_not_locked(src)
    if out.exists():
        _check_not_locked(out)
    if _stamp(src) != plan.source_stamp:
        raise WorkbookUpdateError(f"{src.name} has changed since the preview was made. Open the preview again.")

    pkg = _Package(src)
    wmap = read_workbook_map(src)
    fill_ids = _palette_fill_ids(pkg, wmap)
    for state in (GREEN, YELLOW, RED):
        if state not in fill_ids:
            fill_ids[state] = pkg.add_fill(_DEFAULT_FILLS[state])
    palette = _palette_keys(pkg, fill_ids)

    for ch in plan.changes:
        new_xf = pkg.xf_with_fill(pkg.cell_style(ch.sheet, ch.coordinate), fill_ids[ch.new_state])
        pkg.set_cell_style(ch.sheet, ch.coordinate, new_xf)

    legend_expected: dict[str, dict[str, tuple[str | None, str | None]]] = {}
    legend = [wmap.sheet(name) for name in plan.legend_sheets]
    expected_style = {name: "old" for name in plan.legend_old_sheets}
    if any(sm.legend_style != expected_style.get(sm.name, "relabel") for sm in legend):
        raise WorkbookUpdateError(f"{src.name} has changed since the preview was made. Open the preview again.")
    error = _legend_conflict_error([sm for sm in legend if sm.legend_style == "old"])
    if error:
        raise error
    for sm in legend:
        if sm.legend_style == "old":
            legend_expected[sm.name] = _rewrite_legend(pkg, sm, fill_ids)
        else:
            legend_expected[sm.name] = _rename_legend_label(pkg, sm)

    log = wmap.rev_log if log_entry and plan.has_work else None
    log_expected = _write_log_entry(pkg, log, plan.log_entry_text(), today or date.today()) if log else {}
    changed_parts = set(pkg.changed_parts())

    tmp = out.with_name(f".{out.stem}.pinginator-{uuid.uuid4().hex[:8]}.tmp{out.suffix}")
    backup = None
    try:
        pkg.save(tmp)
        _verify(src, tmp, plan, palette, changed_parts, legend_expected,
                log.sheet if log else None, log_expected)
        if overwrite:
            backup = backup_path_for(src)
            shutil.copy2(src, backup)
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            tmp.unlink()
    return ApplyResult(out, backup, len(plan.changes), len(legend_expected),
                       f"{log.sheet}!{log.next_row}" if log else None)
