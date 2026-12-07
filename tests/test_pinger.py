import threading
import unittest

from pinginator.pinger import PingAttempt, check_target, parse_ping_output

WIN_SUCCESS = """
Pinging 10.0.0.1 with 32 bytes of data:
Reply from 10.0.0.1: bytes=32 time=12ms TTL=64

Ping statistics for 10.0.0.1:
    Packets: Sent = 1, Received = 1, Lost = 0 (0% loss),
Approximate round trip times in milli-seconds:
    Minimum = 12ms, Maximum = 12ms, Average = 12ms
"""

WIN_SUB_MS = "Reply from 127.0.0.1: bytes=32 time<1ms TTL=128\n"

WIN_TIMEOUT = """
Pinging 10.255.255.1 with 32 bytes of data:
Request timed out.

Ping statistics for 10.255.255.1:
    Packets: Sent = 1, Received = 0, Lost = 1 (100% loss),
"""

# ping.exe exits 0 here even though the host did not answer.
WIN_UNREACHABLE = """
Pinging 10.0.0.99 with 32 bytes of data:
Reply from 10.0.0.5: Destination host unreachable.

Ping statistics for 10.0.0.99:
    Packets: Sent = 1, Received = 1, Lost = 0 (0% loss),
"""

WIN_GENERAL_FAILURE = """
Pinging 10.0.0.7 with 32 bytes of data:
General failure.
"""

WIN_IPV6 = "Reply from ::1: time<1ms\n"

LINUX_SUCCESS = """PING 127.0.0.1 (127.0.0.1) 56(84) bytes of data.
64 bytes from 127.0.0.1: icmp_seq=1 ttl=64 time=0.045 ms

--- 127.0.0.1 ping statistics ---
1 packets transmitted, 1 received, 0% packet loss, time 0ms
"""

LINUX_TIMEOUT = """PING 10.255.255.1 (10.255.255.1) 56(84) bytes of data.

--- 10.255.255.1 ping statistics ---
1 packets transmitted, 0 received, 100% packet loss, time 0ms
"""


class ParseOutputTests(unittest.TestCase):
    def test_windows_success(self):
        r = parse_ping_output(WIN_SUCCESS, 0)
        self.assertTrue(r.reachable)
        self.assertEqual(r.response_ms, 12)

    def test_windows_sub_millisecond(self):
        r = parse_ping_output(WIN_SUB_MS, 0)
        self.assertTrue(r.reachable)
        self.assertEqual(r.response_ms, 0.0)

    def test_windows_timeout(self):
        r = parse_ping_output(WIN_TIMEOUT, 1)
        self.assertFalse(r.reachable)
        self.assertEqual(r.status, "Timed Out")

    def test_windows_unreachable_with_exit_code_zero(self):
        r = parse_ping_output(WIN_UNREACHABLE, 0)
        self.assertFalse(r.reachable)
        self.assertEqual(r.status, "Unreachable")

    def test_windows_general_failure(self):
        r = parse_ping_output(WIN_GENERAL_FAILURE, 1)
        self.assertFalse(r.reachable)
        self.assertEqual(r.status, "General Failure")

    def test_windows_ipv6_success(self):
        self.assertTrue(parse_ping_output(WIN_IPV6, 0).reachable)

    def test_linux_success(self):
        r = parse_ping_output(LINUX_SUCCESS, 0)
        self.assertTrue(r.reachable)
        self.assertAlmostEqual(r.response_ms, 0.045)

    def test_linux_timeout(self):
        r = parse_ping_output(LINUX_TIMEOUT, 1)
        self.assertFalse(r.reachable)
        self.assertEqual(r.status, "Timed Out")

    def test_empty_output(self):
        r = parse_ping_output("", 1)
        self.assertFalse(r.reachable)


OK = PingAttempt(True, "Reachable", 5.0, "reply")
FAIL = PingAttempt(False, "Timed Out", None, "Request timed out.")


def fake_ping(sequence):
    calls = []

    def ping(ip, timeout_ms):
        calls.append(ip)
        return sequence[len(calls) - 1]
    return ping, calls


def resolve_ok(target):
    return "10.0.0.1", ""


class CheckTargetTests(unittest.TestCase):
    def test_success_first_try(self):
        ping, calls = fake_ping([OK])
        out = check_target("x", 1000, retry_delay=0, ping_func=ping, resolve_func=resolve_ok)
        self.assertTrue(out.reachable)
        self.assertEqual(out.attempts, 1)
        self.assertEqual(len(calls), 1)

    def test_success_on_retry(self):
        ping, calls = fake_ping([FAIL, OK])
        retried = []
        out = check_target("x", 1000, retry_delay=0, ping_func=ping, resolve_func=resolve_ok,
                           on_retry=retried.append)
        self.assertTrue(out.reachable)
        self.assertEqual(out.attempts, 2)
        self.assertEqual(len(retried), 1)

    def test_fails_after_both_attempts(self):
        ping, calls = fake_ping([FAIL, FAIL])
        out = check_target("x", 1000, retry_delay=0, ping_func=ping, resolve_func=resolve_ok)
        self.assertFalse(out.reachable)
        self.assertEqual(out.attempts, 2)
        self.assertEqual(out.status, "Timed Out")

    def test_dns_failure_is_not_pinged(self):
        ping, calls = fake_ping([])
        out = check_target("nope.invalid", 1000, ping_func=ping,
                           resolve_func=lambda t: (None, "DNS lookup failed: not found"))
        self.assertFalse(out.reachable)
        self.assertEqual(out.status, "DNS Failed")
        self.assertEqual(out.attempts, 0)
        self.assertEqual(calls, [])

    def test_stop_skips_retry(self):
        stop = threading.Event()
        stop.set()
        ping, calls = fake_ping([FAIL, OK])
        out = check_target("x", 1000, retry_delay=5, stop_event=stop, ping_func=ping, resolve_func=resolve_ok)
        self.assertFalse(out.reachable)
        self.assertEqual(out.attempts, 1)
        self.assertIn("stopped", out.detail)


if __name__ == "__main__":
    unittest.main()
