import datetime as dt
import os
import shutil
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "samples"))

import make_sample_workbook  # noqa: E402

NOW = dt.datetime(2026, 11, 20, 9, 30, 0)


@pytest.fixture
def env(tmp_path):
    wb = str(tmp_path / "open_claims.xlsx")
    make_sample_workbook.build(wb)
    return {"wb": wb, "base": str(tmp_path / "shared"), "tmp": tmp_path}
