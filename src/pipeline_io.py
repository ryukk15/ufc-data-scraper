"""Publish workbooks by rename so readers never see a partial ZIP file."""
from pathlib import Path


def atomic_workbook_save(workbook, filename):
    filename = Path(filename)
    temporary = filename.with_suffix(".tmp.xlsx")
    workbook.save(temporary)
    temporary.replace(filename)
