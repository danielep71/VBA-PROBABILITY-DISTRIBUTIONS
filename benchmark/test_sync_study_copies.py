"""#493: tests of sync_study_copies.py on grids made up here."""
import contextlib
import io
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import sync_study_copies as S  # noqa: E402

HEADER = "function,vba_kernel,claim,metric,arg1,arg2,arg3,arg4,reference,observed_vba,regime,evidence_set,expected_error"
STUDY_HEADER = "function,vba_kernel,arg1,arg2,arg3,reference,observed_vba"
RECORD_HEADER = "grid,row,function,arguments,regime,old_reference,new_reference,relative_change,issue"


def tree(main_rows, study_rows):
    root = tempfile.mkdtemp(prefix="sync-copies-")
    os.makedirs(os.path.join(root, "beta_f_unbalanced"))
    os.makedirs(os.path.join(root, "cdf_large_shape"))
    files = {S.MAIN: [HEADER, *main_rows],
             "beta_f_unbalanced/beta_f_unbalanced_grid.csv": [STUDY_HEADER, *study_rows],
             "cdf_large_shape/cdf_large_shape_grid.csv": [HEADER],
             "study_reference_rebase.csv": [RECORD_HEADER]}
    for rel, lines in files.items():
        with open(os.path.join(root, rel), "w", encoding="utf-8", newline="") as f:
            f.write("\n".join(lines) + "\n")
    return root


def run(argv, root):
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = S.main(argv, root=root)
    return code, out.getvalue()


def text(root, rel):
    with open(os.path.join(root, rel), encoding="utf-8", newline="") as f:
        return f.read()


MAIN_ROW = "Beta_Density,K,rel<=1E-12,rel,0.5,2.0,3.0,,{ref},OBS,unbalanced,beta_f_unbalanced,"
STUDY_ROW = "Beta_Density,K,0.5,2.0,3.0,1.875,OBS"


class Sync(unittest.TestCase):
    def test_check_fails_and_write_patches_only_the_reference(self):
        root = tree([MAIN_ROW.format(ref="1.8750000001")], [STUDY_ROW])
        self.assertEqual(run(["--check"], root)[0], 1)
        self.assertEqual(run(["--write"], root)[0], 0)
        self.assertEqual(text(root, S.MAIN).splitlines()[1], MAIN_ROW.format(ref="1.875"))
        self.assertIn(",1.8750000001,1.875,", text(root, "study_reference_rebase.csv"))
        self.assertEqual(run(["--check"], root)[0], 0)

    def test_a_row_patch_refuses_leaves_the_grid_untouched(self):
        root = tree([MAIN_ROW.format(ref='"1.8750000001"')], [STUDY_ROW])
        before = text(root, S.MAIN)
        code, out = run(["--write"], root)
        self.assertEqual(code, 1)
        self.assertIn("nothing written", out)
        self.assertEqual(text(root, S.MAIN), before)
        self.assertEqual(text(root, "study_reference_rebase.csv"), RECORD_HEADER + "\n")

    def test_a_copy_without_its_study_row_fails(self):
        root = tree([MAIN_ROW.format(ref="1.875")], [])
        self.assertEqual(run(["--check"], root)[0], 1)


if __name__ == "__main__":
    unittest.main()
