"""Background worker that pings targets strictly one at a time.

The GUI talks to the scanner only through:
  * ``scanner.delay_seconds`` (a plain float; safe to change while running,
    and the change applies immediately, even to a countdown in progress)
  * ``pause()`` / ``resume()`` / ``stop()``
  * messages placed on ``out_queue`` as ``(kind, data_dict)`` tuples:
      pinging  {loop, index, target}
      retrying {loop, index, target, status, delay}
      result   {result: PingResult}
      waiting  {loop, index, remaining, paused}
      waited   {delay}
      paused   {loop, index}
      finished {reason: completed|stopped|error, error?}
"""

from __future__ import annotations

import math
import queue
import threading
import time
from datetime import datetime
from typing import Callable, Mapping, Sequence

from .models import PingResult
from .pinger import RETRIES, RETRY_DELAY_S, check_target
from .targets import TargetDetail


class Scanner(threading.Thread):
    def __init__(
        self,
        targets: Sequence[str],
        *,
        timeout_ms: int,
        delay_seconds: float,
        loops: int,
        out_queue: queue.Queue,
        retries: int = RETRIES,
        retry_delay: float = RETRY_DELAY_S,
        check_func: Callable = check_target,
        tick: float = 0.25,
        details: Mapping[str, TargetDetail] | None = None,
    ) -> None:
        super().__init__(name="PinginatorScanner", daemon=True)
        self.targets = list(targets)
        self.details = dict(details or {})
        self.timeout_ms = int(timeout_ms)
        self.delay_seconds = float(delay_seconds)
        self.loops = max(1, int(loops))
        self.retries = retries
        self.retry_delay = retry_delay
        self._queue = out_queue
        self._check = check_func
        self._tick = tick
        self._stop_event = threading.Event()
        self._run_event = threading.Event()   # set = running, clear = paused
        self._run_event.set()

    # ---- control (called from the GUI thread) ------------------------------
    def stop(self) -> None:
        self._stop_event.set()
        self._run_event.set()      # wake a paused scanner so it can exit

    def pause(self) -> None:
        if not self._stop_event.is_set():
            self._run_event.clear()

    def resume(self) -> None:
        self._run_event.set()

    @property
    def paused(self) -> bool:
        return not self._run_event.is_set()

    @property
    def stopped(self) -> bool:
        return self._stop_event.is_set()

    # ---- worker ------------------------------------------------------------
    def _post(self, kind: str, **data) -> None:
        self._queue.put((kind, data))

    def run(self) -> None:
        try:
            reason = self._scan()
            self._post("finished", reason=reason)
        except Exception as exc:  # never let the thread die silently
            self._post("finished", reason="error", error=f"{type(exc).__name__}: {exc}")

    def _scan(self) -> str:
        total = len(self.targets)
        for loop in range(1, self.loops + 1):
            for index, target in enumerate(self.targets, start=1):
                if not self._wait_while_paused(loop, index):
                    return "stopped"

                self._post("pinging", loop=loop, index=index, target=target)
                outcome = self._check(
                    target,
                    self.timeout_ms,
                    retries=self.retries,
                    retry_delay=self.retry_delay,
                    stop_event=self._stop_event,
                    on_retry=lambda attempt, l=loop, i=index, t=target: self._post(
                        "retrying", loop=l, index=i, target=t,
                        status=attempt.status, delay=self.retry_delay,
                    ),
                )
                self._post("result", result=PingResult(
                    loop=loop,
                    index=index,
                    target=target,
                    resolved_ip=outcome.resolved_ip,
                    reachable=outcome.reachable,
                    status=outcome.status,
                    attempts=outcome.attempts,
                    response_ms=outcome.response_ms,
                    timestamp=datetime.now(),
                    detail=outcome.detail,
                    sheet=self.details.get(target, TargetDetail()).sheet,
                    description=self.details.get(target, TargetDetail()).description,
                ))

                if self.stopped:
                    return "stopped"
                if loop == self.loops and index == total:
                    break  # last ping of the whole run: no trailing delay
                # The delay also applies between loops (last target -> first target).
                if not self._delay(loop, index):
                    return "stopped"
        return "completed"

    def _wait_while_paused(self, loop: int, index: int) -> bool:
        announced = False
        while not self._run_event.is_set():
            if not announced:
                self._post("paused", loop=loop, index=index)
                announced = True
            self._run_event.wait(self._tick)
        return not self.stopped

    def _delay(self, loop: int, index: int) -> bool:
        """Wait ``delay_seconds``. Re-reads the delay every tick; the countdown freezes while paused."""
        elapsed = 0.0
        last = time.monotonic()
        last_reported: tuple[int, bool] | None = None
        while True:
            if self.stopped:
                return False
            now = time.monotonic()
            paused = self.paused
            if not paused:
                elapsed += now - last
            last = now

            delay = max(0.0, float(self.delay_seconds))
            remaining = delay - elapsed
            if remaining <= 0:
                self._post("waited", delay=delay)
                return True

            state = (math.ceil(remaining), paused)
            if state != last_reported:
                self._post("waiting", loop=loop, index=index, remaining=remaining, paused=paused)
                last_reported = state
            self._stop_event.wait(min(self._tick, remaining))
