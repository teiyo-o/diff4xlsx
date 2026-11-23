"""Exercise the packaged CLI on each release platform."""
import json
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

binary = Path(sys.argv[1]).resolve()
version = subprocess.check_output([binary, "--version"], text=True).strip()
if version != f"diff4xlsx {sys.argv[2]}":
    sys.exit(f"Expected {sys.argv[2]}, got {version}")

with TemporaryDirectory() as folder:
    report = Path(folder) / "changes.xlsx"
    result = subprocess.run(
        [binary, "samples/budget_old.xlsx", "samples/budget_new.xlsx", "--json", "-o", report],
        stdout=subprocess.PIPE, text=True,
    )
    if result.returncode != 1 or not report.is_file():
        sys.exit("Expected differences and an Excel report")

    if not any(c["kind"] == "formula_replaced" and c["cell"] == "D13"
               for c in json.loads(result.stdout)):
        sys.exit("Missing formula warning in the budget sample")
