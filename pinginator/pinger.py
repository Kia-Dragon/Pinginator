"""Ping a single target using the operating system's ping command.

No GUI code lives here so it can be tested and reused on its own.

Windows note: ping.exe can exit with code 0 even when the reply is
"Destination host unreachable" (sent by a router).  Success is therefore
decided by looking for a real echo reply in the output (``TTL=`` / ``time=``),
never by the exit code alone.
"""

from __future__ import annotations

import ipaddress
import math
import os
import re
import socket
import subprocess
import threading
import time
from dataclasses import dataclass, replace
from typing import Callable

RETRIES = 1            # Extra attempts after a failed ping
RETRY_DELAY_S = 2.0    # Short pause before the retry

# Failures caused by this PC (no network, adapter down, ping.exe missing), not by the target.
LOCAL_ERROR_STATUSES = frozenset({"General Failure", "Transmit Failed", "Error"})

_TIME_RE = re.compile(r"time\s*([=<])\s*([\d.,]+)\s*ms", re.IGNORECASE)


@dataclass(frozen=True)
class PingAttempt:
    reachable: bool
    status: str
    response_ms: float | None
    detail: str


@dataclass(frozen=True)
class CheckOutcome:
    resolved_ip: str | None
    reachable: bool
    status: str
    attempts: int
    response_ms: float | None
    detail: str


# --------------------------------------------------------------------------- #
# Command building and output parsing
# --------------------------------------------------------------------------- #
def build_ping_command(ip: str, timeout_ms: int) -> list[str]:
    version = ipaddress.ip_address(ip).version
    if os.name == "nt":
        return ["ping", "-n", "1", "-w", str(int(timeout_ms)), "-4" if version == 4 else "-6", ip]
    seconds = max(1, math.ceil(timeout_ms / 1000))
    cmd = ["ping", "-c", "1", "-W", str(seconds), ip]
    if version == 6:
        cmd.insert(1, "-6")
    return cmd


def _parse_ms(match: re.Match | None) -> float | None:
    if match is None:
        return None
    try:
        value = float(match.group(2).replace(",", "."))
    except ValueError:
        return None
    return 0.0 if match.group(1) == "<" else value


def parse_ping_output(output: str, returncode: int) -> PingAttempt:
    lines = [ln.strip() for ln in output.splitlines() if ln.strip()]

    # A genuine echo reply has a TTL (IPv4) or a round-trip time (IPv6 on Windows).
    for line in lines:
        low = line.lower()
        match = _TIME_RE.search(line)
        if ("ttl=" in low or match) and "unreachable" not in low and "expired" not in low:
            return PingAttempt(True, "Reachable", _parse_ms(match), line)

    def first_line_with(*needles: str) -> str | None:
        for line in lines:
            low = line.lower()
            if any(n in low for n in needles):
                return line
        return None

    checks = (
        (("unreachable",), "Unreachable"),
        (("ttl expired", "time to live exceeded"), "TTL Expired"),
        (("could not find host", "unknown host", "name or service not known"), "DNS Failed"),
        (("general failure",), "General Failure"),
        (("transmit failed",), "Transmit Failed"),
        (("timed out", "100% packet loss", "100% loss"), "Timed Out"),
    )
    for needles, status in checks:
        line = first_line_with(*needles)
        if line is not None:
            return PingAttempt(False, status, None, line)

    detail = lines[-1] if lines else f"ping exited with code {returncode}"
    return PingAttempt(False, "No Reply", None, detail)


def _decode(data: bytes) -> str:
    if os.name == "nt":
        try:
            return data.decode("oem", errors="replace")
        except LookupError:
            pass
    return data.decode("utf-8", errors="replace")


# --------------------------------------------------------------------------- #
# Real network operations
# --------------------------------------------------------------------------- #
def ping_once(ip: str, timeout_ms: int) -> PingAttempt:
    """Send exactly one echo request to ``ip``."""
    kwargs: dict = {}
    if os.name == "nt":
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    try:
        proc = subprocess.run(
            build_ping_command(ip, timeout_ms),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            timeout=timeout_ms / 1000 + 10,
            **kwargs,
        )
    except subprocess.TimeoutExpired:
        return PingAttempt(False, "Timed Out", None, "ping command did not finish in time")
    except FileNotFoundError:
        return PingAttempt(False, "Error", None, "ping command not found on this system")
    except OSError as exc:
        return PingAttempt(False, "Error", None, f"could not run ping: {exc}")
    return parse_ping_output(_decode(proc.stdout), proc.returncode)


def resolve_target(target: str) -> tuple[str | None, str]:
    """Return (ip, "") for an IP or resolvable hostname, else (None, error text).

    IPv4 addresses are preferred when a hostname has both.
    """
    try:
        return str(ipaddress.ip_address(target)), ""
    except ValueError:
        pass
    try:
        infos = socket.getaddrinfo(target, None, type=socket.SOCK_STREAM)
    except socket.gaierror as exc:
        return None, f"DNS lookup failed: {exc.strerror or exc}"
    except (UnicodeError, OSError) as exc:
        return None, f"DNS lookup failed: {exc}"
    v4 = [info[4][0] for info in infos if info[0] == socket.AF_INET]
    v6 = [info[4][0] for info in infos if info[0] == socket.AF_INET6]
    if v4:
        return v4[0], ""
    if v6:
        return v6[0], ""
    return None, "DNS lookup returned no addresses"


def check_target(
    target: str,
    timeout_ms: int,
    retries: int = RETRIES,
    retry_delay: float = RETRY_DELAY_S,
    stop_event: threading.Event | None = None,
    on_retry: Callable[[PingAttempt], None] | None = None,
    ping_func: Callable[[str, int], PingAttempt] = ping_once,
    resolve_func: Callable[[str], tuple[str | None, str]] = resolve_target,
) -> CheckOutcome:
    """Resolve and ping ``target``; retry once (by default) before declaring it unreachable."""
    ip, error = resolve_func(target)
    if ip is None:
        return CheckOutcome(None, False, "DNS Failed", 0, None, error)

    attempts = 0
    result: PingAttempt | None = None
    for attempt in range(retries + 1):
        attempts += 1
        result = ping_func(ip, timeout_ms)
        if result.reachable or attempt == retries:
            break
        if on_retry is not None:
            on_retry(result)
        if stop_event is not None:
            if stop_event.wait(retry_delay):
                result = replace(result, detail=f"{result.detail} (scan stopped before retry)")
                break
        else:
            time.sleep(retry_delay)

    assert result is not None
    return CheckOutcome(ip, result.reachable, result.status, attempts, result.response_ms, result.detail)
