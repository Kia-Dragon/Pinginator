import queue
import threading
import time
import unittest

from pinginator.pinger import CheckOutcome
from pinginator.scanner import Scanner


def fake_check(target, timeout_ms, **kwargs):
    reachable = not target.startswith("bad")
    return CheckOutcome("10.0.0.1", reachable, "Reachable" if reachable else "Timed Out",
                        1 if reachable else 2, 1.0 if reachable else None, "")


def drain(q, timeout=10.0):
    messages = []
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            kind, data = q.get(timeout=0.1)
        except queue.Empty:
            continue
        messages.append((kind, data))
        if kind == "finished":
            return messages
    raise AssertionError("scanner did not finish")


class ScannerTests(unittest.TestCase):
    def make(self, targets, delay=0.0, loops=1):
        q = queue.Queue()
        s = Scanner(targets, timeout_ms=100, delay_seconds=delay, loops=loops, out_queue=q,
                    retry_delay=0, check_func=fake_check, tick=0.02)
        return s, q

    def test_order_and_loops(self):
        s, q = self.make(["a", "bad", "c"], loops=2)
        s.start()
        msgs = drain(q)
        results = [d["result"] for k, d in msgs if k == "result"]
        self.assertEqual([(r.loop, r.target) for r in results],
                         [(1, "a"), (1, "bad"), (1, "c"), (2, "a"), (2, "bad"), (2, "c")])
        self.assertEqual(msgs[-1][1]["reason"], "completed")
        # Delay applied between every ping incl. between loops, but not after the last one.
        self.assertEqual(sum(1 for k, _ in msgs if k == "waited"), 5)

    def test_details_copied_to_results(self):
        from pinginator.targets import TargetDetail
        q = queue.Queue()
        s = Scanner(["a", "b"], timeout_ms=100, delay_seconds=0, loops=1, out_queue=q, retry_delay=0,
                    check_func=fake_check, tick=0.02, details={"a": TargetDetail("RTUs", "RTU-1")})
        s.start()
        results = [d["result"] for k, d in drain(q) if k == "result"]
        self.assertEqual((results[0].sheet, results[0].description), ("RTUs", "RTU-1"))
        self.assertEqual((results[1].sheet, results[1].description), ("", ""))

    def test_delay_is_honored(self):
        s, q = self.make(["a", "b"], delay=0.4)
        t0 = time.monotonic()
        s.start()
        drain(q)
        self.assertGreaterEqual(time.monotonic() - t0, 0.39)

    def test_stop_interrupts_delay(self):
        s, q = self.make(["a", "b"], delay=30)
        s.start()
        time.sleep(0.2)
        t0 = time.monotonic()
        s.stop()
        msgs = drain(q, timeout=3)
        self.assertLess(time.monotonic() - t0, 1.0)
        self.assertEqual(msgs[-1][1]["reason"], "stopped")
        self.assertEqual(sum(1 for k, _ in msgs if k == "result"), 1)

    def test_delay_change_applies_mid_wait(self):
        s, q = self.make(["a", "b"], delay=30)
        s.start()
        time.sleep(0.2)
        s.delay_seconds = 0
        msgs = drain(q, timeout=3)
        self.assertEqual(msgs[-1][1]["reason"], "completed")

    def test_pause_and_resume(self):
        s, q = self.make(["a", "b", "c"], delay=0.1)
        s.pause()
        s.start()
        time.sleep(0.3)
        self.assertTrue(q.qsize() >= 1)  # "paused" message
        kinds = [q.get()[0] for _ in range(q.qsize())]
        self.assertNotIn("result", kinds)
        s.resume()
        msgs = drain(q)
        self.assertEqual(sum(1 for k, _ in msgs if k == "result"), 3)


if __name__ == "__main__":
    unittest.main()
