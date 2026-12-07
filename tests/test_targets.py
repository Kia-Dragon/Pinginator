import tempfile
import unittest
from pathlib import Path

from pinginator.targets import TargetDetail, extract_targets_from_file, parse_targets, validate_target


class ValidateTests(unittest.TestCase):
    def test_valid(self):
        for entry in ("10.0.0.1", "192.168.1.254", "::1", "fe80::1", "localhost",
                      "plc-line3.local", "server01.example.com", "HOST_A", "example.com."):
            with self.subTest(entry=entry):
                validate_target(entry)

    def test_invalid(self):
        for entry in ("10.0.0.256", "10.0.0", "1.2.3.4a", "10.0.0.1 10.0.0.2", "my host",
                      "10.0.0.0/24", "10.0.0.1:80", "http://x", "bad..name", "-bad.com",
                      "bad-.com", "café.local", "a@b", "1234"):
            with self.subTest(entry=entry):
                with self.assertRaises(ValueError):
                    validate_target(entry)

    def test_ip_normalized(self):
        self.assertEqual(validate_target(" 10.0.0.1 "), "10.0.0.1")
        self.assertEqual(validate_target("0:0:0:0:0:0:0:1"), "::1")


class ParseTests(unittest.TestCase):
    def test_comments_blank_lines_and_duplicates(self):
        text = """
        # Plant floor
        10.0.0.1
        10.0.0.2   # PLC 2
        10.0.0.1
        Server01
        server01

        10.0.0.300
        """
        result = parse_targets(text)
        self.assertEqual(result.targets, ["10.0.0.1", "10.0.0.2", "Server01"])
        self.assertEqual(result.duplicates, 2)
        self.assertEqual(len(result.problems), 1)
        self.assertEqual(result.problems[0].entry, "10.0.0.300")
        self.assertEqual(result.problems[0].line, 9)


class DescriptionTests(unittest.TestCase):
    def test_typed_list_descriptions(self):
        r = parse_targets("192.168.1.10  # Boiler PLC\n192.168.1.11\nhmi01 #  Line 3 HMI  \n")
        self.assertEqual(r.details["192.168.1.10"].description, "Boiler PLC")
        self.assertEqual(r.details["192.168.1.11"].description, "")
        self.assertEqual(r.details["hmi01"].description, "Line 3 HMI")
        self.assertFalse(r.has_sheets)

    def test_cell_reference_kept_outside_a_sheet_group(self):
        r = parse_targets("10.0.0.1  # B2 boiler\n")
        self.assertEqual(r.details["10.0.0.1"], TargetDetail("", "B2 boiler"))

    def test_workbook_style_list(self):
        text = """# === Chillers ===
10.0.40.21       # A5 Chiller 1
10.0.40.22       # A6 Chiller 2 # spare

# === RTUs ===
10.0.40.67       # A5 RTU-1 BMS controller
10.0.40.68       # A7
10.0.40.21       # A9 duplicate, ignored
"""
        r = parse_targets(text)
        self.assertEqual(r.targets, ["10.0.40.21", "10.0.40.22", "10.0.40.67", "10.0.40.68"])
        self.assertEqual(r.details["10.0.40.21"], TargetDetail("Chillers", "Chiller 1"))
        self.assertEqual(r.details["10.0.40.22"], TargetDetail("Chillers", "Chiller 2 # spare"))
        self.assertEqual(r.details["10.0.40.67"], TargetDetail("RTUs", "RTU-1 BMS controller"))
        self.assertEqual(r.details["10.0.40.68"], TargetDetail("RTUs", ""))
        self.assertTrue(r.has_sheets)
        self.assertEqual(r.duplicates, 1)

    def test_plain_comment_lines_are_not_headings(self):
        r = parse_targets("# Plant floor\n10.0.0.1 # PLC\n")
        self.assertEqual(r.details["10.0.0.1"], TargetDetail("", "PLC"))


class FileTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_csv_with_header(self):
        p = self.dir / "list.csv"
        p.write_text("IP Address,Description\n10.0.0.1,PLC\n,\nhmi01,HMI\n", encoding="utf-8")
        self.assertEqual(extract_targets_from_file(p), ["10.0.0.1", "hmi01"])

    def test_csv_hostname_header_word(self):
        p = self.dir / "list.csv"
        p.write_text("Hostname\nhmi01\n", encoding="utf-8")
        self.assertEqual(extract_targets_from_file(p), ["hmi01"])

    def test_csv_without_header(self):
        p = self.dir / "list.csv"
        p.write_text("10.0.0.1,PLC\n10.0.0.2,HMI\n", encoding="utf-8")
        self.assertEqual(extract_targets_from_file(p), ["10.0.0.1", "10.0.0.2"])

    def test_txt_with_bom(self):
        p = self.dir / "list.txt"
        p.write_bytes("﻿10.0.0.1\r\nhost2\r\n".encode("utf-8"))
        self.assertEqual(extract_targets_from_file(p), ["10.0.0.1", "host2"])


if __name__ == "__main__":
    unittest.main()
