from importlib.metadata import version

import openpyxl_drawings


def test_version_matches_distribution_metadata():
    assert openpyxl_drawings.__version__ == version("openpyxl-drawings")
    assert openpyxl_drawings.__version__ != "unknown"
