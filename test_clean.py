import tempfile, unittest
from clean import clean, demo, Path, load_workbook


class Register(unittest.TestCase):
    def test_output(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(d) / "in.xlsx"
            out = Path(d) / "out.xlsx"
            demo(src)
            original = src.read_bytes()
            self.assertEqual(clean(src, out), (3, 4))
            b = load_workbook(out)
            self.assertEqual(
                list(b.worksheets[0].values)[1:],
                [("A-01", "Кабель USB", 5), ("B2", "Чехол", 0), ("E5", "Зарядка", 3)],
            )
            self.assertEqual(b.worksheets[1]["C5"].data_type, "s")
            self.assertEqual(src.read_bytes(), original)
            with self.assertRaises(FileExistsError):
                clean(src, out)
