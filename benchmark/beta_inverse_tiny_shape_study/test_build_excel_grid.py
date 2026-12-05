"""#518: build_excel_grid.py keeps the committed observations when it runs again."""
import os
import shutil
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_excel_grid as B  # noqa: E402


class KeepObservations(unittest.TestCase):
    def test_a_rerun_keeps_every_observation(self):
        with tempfile.TemporaryDirectory() as d:
            grid = os.path.join(d, "grid.csv")
            shutil.copy(B.GRID, grid)
            with open(grid, encoding="utf-8") as f:
                lines = f.read().splitlines()
            filled = [lines[0]] + [l.rsplit(",", 2)[0] + ",3FE0000000000000,3FE0000000000001"
                                   for l in lines[1:]]
            with open(grid, "w", encoding="utf-8", newline="") as f:
                f.write("\n".join(filled) + "\n")
            saved = B.GRID
            B.GRID = grid
            try:
                B.main([])
            finally:
                B.GRID = saved
            with open(grid, encoding="utf-8") as f:
                self.assertEqual(f.read().splitlines(), filled)


if __name__ == "__main__":
    unittest.main()
