import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
import fortigate as fg

SAMPLE = "examples/addresses.csv"
EXPECTED = Path("examples/expected.txt").read_text()


def run(*args):
    with contextlib.redirect_stdout(io.StringIO()) as output:
        fg.main(list(map(str, args)))
        return output.getvalue()


class Tests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_example(self):
        self.assertEqual(run("cli", SAMPLE, "--group", "demo"), EXPECTED)
        self.assertIn("198.51.100.0,255.255.255.0,", run("split", SAMPLE))

    def test_excel_round_trip(self):
        path = self.root / "formatted.xlsx"
        run("format", SAMPLE, "--group", "demo", "-o", path)
        self.assertEqual(run("cli", path), EXPECTED)
        book = Workbook()
        book.active.append(["Address"])
        book.active.append(["=1+1"])
        book.save(path)
        with self.assertRaises(ValueError):
            fg.read_table(path)

    def test_named(self):
        row = ["demo", "192.0.2.0", "255.255.255.0"]
        rows = fg.normalize([fg.COLUMNS[:3], row, row], "sites")
        self.assertEqual(rows, [row + ["/24", "ipmask", "sites"]])
        other = rows[0][:-1] + ["other"]
        text = fg.commands(fg.normalize([fg.COLUMNS, *rows, other], "unused"))
        self.assertEqual(text.count("set subnet"), 1)
        self.assertEqual(text.count("append member"), 2)

    def test_invalid(self):
        for bad in ["192.0.2.9/24", "999.0.0.1", "bad..example", "example.org\nend",
                    "https://example.org/path", "bad;end", "192.0.2.0/33"]:
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                fg.parse_address(bad)
        for rows in [[], [["Address"]], [["wrong"], ["a"]],
                     [fg.COLUMNS[:3], ["n", "192.0.2.1", "32"], ["n", "192.0.2.2", "32"]],
                     [fg.COLUMNS[:3], ["grp", "192.0.2.1", "32"]]]:
            with self.assertRaises(ValueError):
                fg.normalize(rows, "grp")
        self.assertEqual(fg.parse_address("https://www.example.org/")[1], "www.example.org")
        self.assertEqual(fg.parse_address("*.example.org")[0], "wild-example.org")

    def test_output(self):
        path = self.root / "review.txt"
        with contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit):
                run("cli", SAMPLE, "--group", "bad\nend", "-o", path)
            self.assertFalse(path.exists())
            run("cli", SAMPLE, "--group", "demo", "-o", path)
            with self.assertRaises(SystemExit):
                run("cli", SAMPLE, "-o", path)
        self.assertEqual(path.read_text(), EXPECTED)

    def test_admin_reports(self):
        paths = [self.root / name for name in ("a.conf", "b.conf")]
        for path in paths:
            path.write_text('config system admin\nedit "reviewer"\nset accprofile "audit"\n'
                            'set comment "omit"\nconfig nested\nedit "nested"\nnext\nend\n'
                            'next\nedit "=test"\nnext\nend\n')
        text = run("admins", *paths)
        self.assertEqual(text.count("reviewer,audit"), 2)
        self.assertIn("'=test", text)
        self.assertNotIn("omit", text)
        self.assertNotIn("nested", text)

    def test_inventory(self):
        path = self.root / "notes.txt"
        path.write_text("Net_198.51.100.0/24 Net_192.0.2.0_24 Net_192.0.2.0/24")
        self.assertEqual(run("networks", path).splitlines()[1:],
                         ["Net_192.0.2.0/24", "Net_198.51.100.0/24"])
        self.assertEqual(run("files", self.root).splitlines(), ["Relative path", "notes.txt"])

    def test_password_shape(self):
        value = fg.password()
        self.assertTrue(len(value) == 24 and any(c in "@!#$" for c in value))
