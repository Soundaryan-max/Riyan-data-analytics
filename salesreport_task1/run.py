"""One-click runner: installs libraries, creates sample data, builds the report."""
import os
import subprocess
import sys
from pathlib import Path

BASE = Path(__file__).parent


def run(*args):
    subprocess.check_call([sys.executable, *map(str, args)])


run("-m", "pip", "install", "-r", BASE / "requirements.txt")
run(BASE / "generate_data.py")
run(BASE / "build_report.py")
print("\nSUCCESS! Report is ready in the output folder.")
if hasattr(os, "startfile"):  # Windows: open the Excel file
    try:
        os.startfile(BASE / "output" / "sales_report.xlsx")
    except OSError:
        print("Open output/sales_report.xlsx manually.")
