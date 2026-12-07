"""Update the fill color of IP cells in an existing .xlsx, changing nothing else.

Why not just use openpyxl to save?  openpyxl rebuilds the whole file, which
resets comment box sizes/positions and drops printer settings.  An .xlsx is a
zip of XML parts, so instead we:

  * point only the affected <c> cells at a different cell style (the "s" attribute),
  * append any needed styles / fills to xl/styles.xml (existing entries untouched),
  * copy every other part of the package unchanged.

The green / yellow used are taken from the workbook's own legend swatches
("Pings correctly" / "Ping not conducted successfully") so they match exactly.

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
from datetime import datetime
from pathlib import Path
from typing import Sequence

from .models import PingResult
from .report import ACCESSIBLE, summarize_targets
from .workbook_map import GREEN, WHITE, YELLOW, WorkbookMap, normalize_ip, read_workbook_map

OTHER = "other color"

_DEFAULT_FILLS = {
    GREEN: '<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/>'
           '<bgColor indexed="64"/></patternFill></fill>',
    YELLOW: '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/>'
            '<bgColor indexed="64"/></patternFill></fill>',
}

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

_FILLS_RE = re.compile(r"(<fills\b[^>]*>)(.*?)(</fills>)", re.S)
_CELLXFS_RE = re.compile(r"(<cellXfs\b[^>]*>)(.*?)(</cellXfs>)", re.S)
_XF_RE = re.compile(r"<xf\b[^>]*?/>|<xf\b[^>]*?>.*?</xf>", re.S)
_FILL_RE = re.compile(r"<fill\b[^>]*?/>|<fill\b[^>]*?>.*?</fill>", re.S)
_OPEN_TAG_RE = re.compile(r"^<[^>]*>")
_S_ATTR_RE = re.compile(r'(<c\b[^>]*?)\ss="\d+"')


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

    def _cell_tag(self, sheet: str, coord: str) -> re.Match:
        m = re.search(r'<c\b[^>]*?\sr="' + re.escape(coord) + r'"[^>]*>', self._sheet(sheet))
        if m is None:
            raise WorkbookUpdateError(f"Cell {sheet}!{coord} was not found in the file.")
        return m

    def cell_style(self, sheet: str, coord: str) -> int:
        s = _get_attr(self._cell_tag(sheet, coord).group(0), "s")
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
        return _fill_key(self.fill_xml(self.fill_id_of_xf(self.cell_style(sheet, coord))))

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
        xml = self._sheet(sheet)
        self._sheet_xml[sheet] = xml[:m.start()] + _set_attr(m.group(0), "s", str(xf_index)) + xml[m.end():]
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


@dataclass
class ColorPlan:
    workbook: Path
    changes: list[CellChange]
    already_correct: Counter = field(default_factory=Counter)   # sheet -> count
    not_pinged: int = 0
    not_in_workbook: list[str] = field(default_factory=list)
    sheet_order: list[str] = field(default_factory=list)
    legend_found: dict[str, bool] = field(default_factory=dict)
    source_stamp: tuple[int, int] = (0, 0)                       # (mtime_ns, size) at preview time

    def by_sheet(self) -> dict[str, Counter]:
        out: dict[str, Counter] = {}
        for ch in self.changes:
            out.setdefault(ch.sheet, Counter())[(ch.old_state, ch.new_state)] += 1
        return out


def _stamp(path: Path) -> tuple[int, int]:
    st = path.stat()
    return (st.st_mtime_ns, st.st_size)


def _palette_fill_ids(pkg: _Package, wmap: WorkbookMap) -> dict[str, int]:
    """Fill ids of the legend swatches for green / yellow, where present."""
    found: dict[str, int] = {}
    for sm in wmap.sheets:
        for state in (GREEN, YELLOW):
            if state in found or state not in sm.legend:
                continue
            try:
                fill_id = pkg.fill_id_of_xf(pkg.cell_style(sm.name, sm.legend[state]))
            except (WorkbookUpdateError, IndexError):
                continue
            if _fill_key(pkg.fill_xml(fill_id)) != ("none",):
                found[state] = fill_id
    return found


def _palette_keys(pkg: _Package, fill_ids: dict[str, int]) -> dict[str, tuple]:
    return {state: _fill_key(pkg.fill_xml(fill_ids[state])) if state in fill_ids else _fill_key(_DEFAULT_FILLS[state])
            for state in (GREEN, YELLOW)}


def _state_of(key: tuple, palette: dict[str, tuple]) -> str:
    for state, pkey in palette.items():
        if key == pkey:
            return state
    return WHITE if _is_white(key) else OTHER


def desired_states(results: Sequence[PingResult]) -> dict[str, str]:
    """IP -> green (Accessible every time) or yellow (Not Accessible / Intermittent)."""
    out = {}
    for s in summarize_targets(results):
        ip = normalize_ip(s.target)
        if ip is not None:
            out[ip] = GREEN if s.category == ACCESSIBLE else YELLOW
    return out


def plan_color_update(workbook: str | Path, results: Sequence[PingResult]) -> ColorPlan:
    path = Path(workbook)
    wmap = read_workbook_map(path)
    pkg = _Package(path)
    fill_ids = _palette_fill_ids(pkg, wmap)
    palette = _palette_keys(pkg, fill_ids)
    wanted = desired_states(results)

    plan = ColorPlan(workbook=path, changes=[], sheet_order=[s.name for s in wmap.sheets],
                     legend_found={state: state in fill_ids for state in (GREEN, YELLOW)},
                     source_stamp=_stamp(path))
    found: set[str] = set()
    for sm in wmap.sheets:
        for cell in sm.ip_cells:
            want = wanted.get(cell.ip)
            if want is None:
                plan.not_pinged += 1          # left exactly as it is
                continue
            found.add(cell.ip)
            current = _state_of(pkg.cell_fill_key(sm.name, cell.coordinate), palette)
            if current == want:
                plan.already_correct[sm.name] += 1
            else:
                plan.changes.append(CellChange(sm.name, cell.coordinate, cell.ip, cell.description, current, want))
    plan.not_in_workbook = [ip for ip in wanted if ip not in found]
    return plan


def summary_lines(plan: ColorPlan) -> list[str]:
    lines = []
    by_sheet = plan.by_sheet()
    for sheet in plan.sheet_order:
        counter = by_sheet.get(sheet)
        correct = plan.already_correct.get(sheet, 0)
        if not counter and not correct:
            continue
        parts = [f"{n} {old} → {new}" for (old, new), n in sorted(counter.items())] if counter else ["no changes"]
        tail = f"   ({correct} already correct)" if correct else ""
        lines.append(f"{sheet}: {', '.join(parts)}{tail}")
    lines.append(f"Not pinged in this run (left unchanged): {plan.not_pinged}")
    if plan.not_in_workbook:
        shown = ", ".join(plan.not_in_workbook[:8]) + (" …" if len(plan.not_in_workbook) > 8 else "")
        lines.append(f"Pinged but not found in this workbook: {len(plan.not_in_workbook)} ({shown})")
    missing = [s for s, ok in plan.legend_found.items() if not ok]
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


def _count_comments(path: Path) -> int:
    from openpyxl import load_workbook
    wb = load_workbook(path)
    try:
        return sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.comment)
    finally:
        wb.close()


def _verify(src: Path, tmp: Path, plan: ColorPlan, palette: dict[str, tuple], changed_parts: set[str]) -> None:
    before, after = _Package(src), _Package(tmp)
    if [i.filename for i in before.infos] != [i.filename for i in after.infos]:
        raise WorkbookUpdateError("Verification failed: the file's parts changed.")
    for name, data in before.data.items():
        if name not in changed_parts and after.data[name] != data:
            raise WorkbookUpdateError(f"Verification failed: {name} changed unexpectedly.")
    for sheet in plan.sheet_order:
        part = before.sheet_parts.get(sheet)
        if part in changed_parts:
            # Apart from cell style references, the sheet XML must be identical.
            if _S_ATTR_RE.sub(r"\1", before._sheet(sheet)) != _S_ATTR_RE.sub(r"\1", after._sheet(sheet)):
                raise WorkbookUpdateError(f"Verification failed: sheet '{sheet}' content changed.")
    for ch in plan.changes:
        if _state_of(after.cell_fill_key(ch.sheet, ch.coordinate), palette) != ch.new_state:
            raise WorkbookUpdateError(f"Verification failed: {ch.sheet}!{ch.coordinate} is not {ch.new_state}.")
    if _count_comments(src) != _count_comments(tmp):
        raise WorkbookUpdateError("Verification failed: cell comments were not preserved.")


def apply_color_plan(plan: ColorPlan, output: str | Path, *, overwrite: bool) -> ApplyResult:
    """Write the colors. ``overwrite`` replaces the source (after a backup copy); otherwise ``output`` is a new file."""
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
    palette = _palette_keys(pkg, fill_ids)
    for state in (GREEN, YELLOW):
        if state not in fill_ids:
            fill_ids[state] = pkg.add_fill(_DEFAULT_FILLS[state])
    for ch in plan.changes:
        new_xf = pkg.xf_with_fill(pkg.cell_style(ch.sheet, ch.coordinate), fill_ids[ch.new_state])
        pkg.set_cell_style(ch.sheet, ch.coordinate, new_xf)
    changed_parts = set(pkg.changed_parts())

    tmp = out.with_name(f".{out.stem}.pinginator-{uuid.uuid4().hex[:8]}.tmp{out.suffix}")
    backup = None
    try:
        pkg.save(tmp)
        _verify(src, tmp, plan, palette, changed_parts)
        if overwrite:
            backup = backup_path_for(src)
            shutil.copy2(src, backup)
        os.replace(tmp, out)
    finally:
        if tmp.exists():
            tmp.unlink()
    return ApplyResult(out, backup, len(plan.changes))
