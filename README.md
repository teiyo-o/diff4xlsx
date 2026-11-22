<div align="center">

<img src=".github/logo.svg" width="110" alt="">

# diff4xlsx

**See what changed between two spreadsheets, down to the formula.**

![Version](https://img.shields.io/badge/release-v0.1.0-168254)
![Platforms](https://img.shields.io/badge/Windows%20%7C%20macOS%20%7C%20Linux-25354a)
![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB)
![Docker](https://img.shields.io/badge/Docker-available-2496ED)

[Quick start](#quick-start) · [Install](#install) · [Examples](#examples) · [File formats](#file-formats) · [Automation](#automation)

</div>

A budget total still looks right, but someone pasted a number over the formula.
**diff4xlsx** shows you where it happened and what the cell used to contain.
It runs locally in your terminal, without Excel or a file upload.

## Quick start

After [installation](#install), run this from the project folder with the [sample budgets](samples/).

```sh
diff4xlsx samples/budget_old.xlsx samples/budget_new.xlsx -o changes.xlsx
```

Here's part of the output. Open `changes.xlsx` to review the full report.

```diff
 Sheet "Budget"
     D5        Value changed  (Marketing, Mar)
               4,000  ->  4,500
+              +500, +12.5%
+    Row 7     Row added  (Training)
-    Row 8     Row removed  (Travel)
   ! D13       Formula replaced by a typed value  (Total, Mar)
               =SUM(D4:D12)  ->  21,300
               It will no longer update when other cells change
```

The sample has **5 direct changes** and **9 formula results** that changed because of those edits.
Use `--all` to see both. A `!` marks changes worth a closer look, like a new row left out of a total.

## What's new

**November 22, 2026 · v0.1.0** — First release with spreadsheet and VBA comparisons, terminal output, Excel reports and JSON.

## Install

### Standalone downloads

Open [Releases](https://github.com/teiyo-o/diff4xlsx/releases/latest) on GitHub, expand **Assets** and download the file for your computer. No Python installation is needed.
Open a terminal in the download folder and run the commands for your platform.

| Platform | File |
| --- | --- |
| Windows x64 | `diff4xlsx-windows-x64.exe` |
| macOS · Apple silicon | `diff4xlsx-macos-arm64` |
| macOS · Intel | `diff4xlsx-macos-x64` |
| Linux x64 · glibc 2.36+ | `diff4xlsx-linux-x64` |

<details>
<summary><strong>Windows · PowerShell</strong></summary>

```powershell
Rename-Item .\diff4xlsx-windows-x64.exe diff4xlsx.exe
.\diff4xlsx.exe --version
.\diff4xlsx.exe old.xlsx new.xlsx
```

Keep the executable alongside your files or move it to a folder on your PATH to use `diff4xlsx` from anywhere.

</details>

<details>
<summary><strong>macOS and Linux · Terminal</strong></summary>

Replace the filename below with the one you downloaded.

```sh
mkdir -p "$HOME/.local/bin"
install -m 755 diff4xlsx-macos-arm64 "$HOME/.local/bin/diff4xlsx"
export PATH="$HOME/.local/bin:$PATH"
diff4xlsx --version
diff4xlsx old.xlsx new.xlsx
```

If needed, add the `export` line to `~/.zshrc` or `~/.bashrc` for future sessions.
The binaries are unsigned. If your system blocks them, use the Python or Docker instructions below.

</details>

### Python 3.11+ · all platforms

With [pipx](https://pipx.pypa.io/) installed, run this from the folder containing `pyproject.toml`.

```sh
pipx install .
diff4xlsx --version
```

You can also install the release wheel directly with `pipx install ./diff4xlsx-0.1.0-py3-none-any.whl`.

### Docker · all platforms

From the project folder, build the image and mount the current directory as `/files`.
These commands work in PowerShell, Bash and Zsh.

```sh
docker build -t diff4xlsx .
docker run --rm -v "${PWD}:/files:ro" diff4xlsx samples/budget_old.xlsx samples/budget_new.xlsx
```

To save a report, remove `:ro` and append `-o changes.xlsx`. On Linux, add
`--user "$(id -u):$(id -g)"` after `--rm` if the container needs your user ID to write the file.

## Examples

| Task | Command |
| --- | --- |
| Compare two workbooks | `diff4xlsx old.xlsx new.xlsx` |
| Match rows by a specific header | `diff4xlsx samples/employees_old.csv samples/employees_new.csv --key "Employee ID"` |
| Review a change of file format | `diff4xlsx samples/budget_old.xlsx samples/budget_new.ods` |
| Show full VBA changes | `diff4xlsx samples/macros_old.bas samples/macros_new.bas --all` |
| Save a report | `diff4xlsx old.xlsx new.xlsx -o review.xlsx` |
| List all options | `diff4xlsx --help` |

## File formats

| Input | What gets compared |
| --- | --- |
| Excel workbooks and templates (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`) | Sheets, rows, columns, values, formulas and embedded VBA where present |
| Excel `.xls` and `.xlsb` | Saved cell results only for formulas |
| OpenDocument `.ods` and Excel 2003 XML | Spreadsheet data and formulas |
| CSV, TSV, delimited text and HTML tables | Table values. Against a multi-sheet workbook, only the closest matching sheet is used |
| Excel add-ins (`.xlam`) | VBA only when comparing two add-ins |
| Exported VBA (`.bas`, `.cls`, `.frm`, `.vba`) | Source code from two exported files |

Save a decrypted copy of password-protected workbooks before comparing them.
Formula results come from the saved files. Recalculate and save in your spreadsheet editor if those results may be stale.

## Automation

```sh
diff4xlsx old.xlsx new.xlsx --json > changes.json
```

JSON includes dependent formula changes. Diagnostics go to standard error, so the output file contains only JSON on a successful comparison.

| Exit code | Meaning |
| --- | --- |
| `0` | No differences |
| `1` | Differences found, including when a report was saved successfully |
| `2` | Invalid arguments or a file error |
