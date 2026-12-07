"""Parse and validate the target list (IP addresses and hostnames)."""

from __future__ import annotations

import csv
import io
import ipaddress
import re
from dataclasses import dataclass, field
from pathlib import Path

_LABEL_RE = re.compile(r"^[A-Za-z0-9_](?:[A-Za-z0-9_-]{0,61}[A-Za-z0-9_])?$")
_DIGITS_RE = re.compile(r"^[0-9]+$")
_HEADER_WORDS = {
    "ip", "ips", "ip address", "ip addresses", "ipaddress", "address", "addresses",
    "host", "hosts", "hostname", "hostnames", "host name", "target", "targets",
    "name", "device", "devices",
}


@dataclass(frozen=True)
class TargetProblem:
    line: int
    entry: str
    reason: str


@dataclass
class ParseResult:
    targets: list[str] = field(default_factory=list)
    problems: list[TargetProblem] = field(default_factory=list)
    duplicates: int = 0


def validate_target(entry: str) -> str:
    """Return the normalized target, or raise ValueError with a human-readable reason."""
    s = entry.strip()
    if not s:
        raise ValueError("empty entry")

    try:
        return str(ipaddress.ip_address(s))
    except ValueError:
        pass

    if any(ch.isspace() for ch in s):
        raise ValueError("contains a space (put one target per line)")
    if "/" in s:
        raise ValueError("network ranges (CIDR) are not supported; list each address")
    if ":" in s:
        raise ValueError("not a valid IP address (ports and URLs are not allowed)")

    host = s[:-1] if s.endswith(".") else s
    if len(host) > 253:
        raise ValueError("hostname is too long")
    labels = host.split(".")
    if any(not label for label in labels):
        raise ValueError("contains an empty part (e.g. a double dot)")
    if all(_DIGITS_RE.match(label) for label in labels):
        raise ValueError("not a valid IP address")
    if len(labels) >= 3 and all(_DIGITS_RE.match(label) for label in labels[:-1]):
        raise ValueError("looks like a mistyped IP address")
    for label in labels:
        if len(label) > 63:
            raise ValueError(f"part '{label[:20]}...' is longer than 63 characters")
        if not _LABEL_RE.match(label):
            bad = sorted({c for c in label if not ((c.isascii() and c.isalnum()) or c in "-_")})
            if bad:
                raise ValueError(f"illegal character(s): {' '.join(bad)}")
            raise ValueError("a name part cannot start or end with a hyphen")
    return host


def parse_targets(text: str) -> ParseResult:
    """One target per line. ``#`` starts a comment. Duplicates are removed (order kept)."""
    result = ParseResult()
    seen: set[str] = set()
    for line_no, raw in enumerate(text.splitlines(), start=1):
        entry = raw.split("#", 1)[0].strip()
        if not entry:
            continue
        try:
            target = validate_target(entry)
        except ValueError as exc:
            result.problems.append(TargetProblem(line_no, entry, str(exc)))
            continue
        key = target.lower()
        if key in seen:
            result.duplicates += 1
            continue
        seen.add(key)
        result.targets.append(target)
    return result


def _is_valid(entry: str) -> bool:
    try:
        validate_target(entry)
        return True
    except ValueError:
        return False


def extract_targets_from_file(path: str | Path) -> list[str]:
    """Read a .txt (one per line) or .csv (first non-empty cell of each row) file.

    Returns raw lines for the GUI text box; validation happens on Start.
    A CSV header row (e.g. "IP Address") is skipped automatically.
    """
    path = Path(path)
    data = path.read_bytes()
    text = ""
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue

    if path.suffix.lower() != ".csv":
        return [line.rstrip() for line in text.splitlines()]

    out: list[str] = []
    first = True
    for row in csv.reader(io.StringIO(text)):
        cell = next((c.strip() for c in row if c.strip()), "")
        if not cell:
            continue
        if first:
            first = False
            if not cell.startswith("#") and (cell.lower() in _HEADER_WORDS or not _is_valid(cell)):
                continue
        out.append(cell)
    return out
