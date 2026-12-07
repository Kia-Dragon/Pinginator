"""Shared data structures."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime


@dataclass(frozen=True)
class PingResult:
    """The outcome of checking one target once (including its retry, if any)."""

    loop: int                   # 1-based loop number
    index: int                  # 1-based position of the target in the list
    target: str                 # As entered by the user (IP or hostname)
    resolved_ip: str | None     # IP actually pinged; None if DNS lookup failed
    reachable: bool
    status: str                 # Reachable / Timed Out / Unreachable / DNS Failed / ...
    attempts: int               # 0 = never pinged (DNS failed), 1 or 2 = pings sent
    response_ms: float | None
    timestamp: datetime
    detail: str = ""            # Raw line from ping output / error text
    sheet: str = ""             # Group / workbook sheet the target was listed under
    description: str = ""       # User's description of the target (text after "#")


@dataclass
class RunInfo:
    """Metadata about one scan, used in report headers."""

    started: datetime
    timeout_ms: int
    loop_enabled: bool
    max_loops: int
    retries: int
    retry_delay_s: float
    target_count: int
    delays_used: list[float] = field(default_factory=list)
    ended: datetime | None = None
    stop_reason: str = "running"  # running / completed / stopped / error
