<div align="center">

<img src=".github/logo.svg" width="110" alt="">

# diff4xlsx

**See what changed between two spreadsheets, down to the formula.**

![Version](https://img.shields.io/badge/release-v0.2.1-168254)
![Platforms](https://img.shields.io/badge/Windows%20%7C%20macOS%20%7C%20Linux-25354a)
![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB)
![Docker](https://img.shields.io/badge/Docker-available-2496ED)

[In Excel](#in-excel) · [Command line](#command-line) · [Install](#install) · [Examples](#examples) · [File formats](#file-formats) · [Automation](#automation)

</div>

A budget total still looks right, but someone pasted a number over the formula.
**diff4xlsx** shows you where it happened and what the cell used to contain.
Use it right inside Excel, or as a command on any system. Comparisons run locally. Cloud files are retrieved through OneDrive or Excel.

## In Excel

<img src=".github/excel.png" alt="The Compare tab in Excel, with the old budget on the left and the new one on the right, and every change in color">

Download the add-in for your computer from [Releases](https://github.com/teiyo-o/diff4xlsx/releases/latest). The **Compare** tab requires desktop Excel with VBA enabled.

**Windows** — Quit Excel and open `diff4xlsx-for-excel.exe` once. Run it again to update or remove the tab.

**macOS** — Open Excel at least once, then quit it with **Command-Q**.

1. Check **Apple menu → About This Mac**. Download `diff4xlsx-for-excel-macos-arm64.zip` for Apple silicon or `diff4xlsx-for-excel-macos-x64.zip` for Intel.
2. Extract the ZIP and double-click `Install.command` inside the extracted folder. Keep the files together. The installer adds the workbook add-in, an AppleScript and a local comparison helper to your user Library.
3. Reopen Excel. To update, quit Excel and run the new installer. To remove the tab, quit Excel and open `Uninstall.command` from the extracted folder.

The downloads are unsigned. If your system blocks the installer or macros, use the [command line](#command-line).

### Compare two versions

Open the newer workbook, select **Compare → Compare with older version** and choose the earlier file.

**OneDrive on Mac** — Choose the older file in Finder, even if it has a cloud icon. The add-in reads a temporary copy and asks Excel to open the file read-only if OneDrive cannot supply it. If you have a link instead, choose **Compare → Compare from OneDrive link** and paste a OneDrive or SharePoint HTTPS workbook link. Excel uses your signed-in account. If the link only opens a browser or your organization blocks access, download the older workbook first and select it in Finder.

For legacy `.xls` and `.xlsb` files the Mac helper compares saved results. Save both as `.xlsx` or `.xlsm` first to compare formulas.

The old version opens on the left and the new one on the right, lined up row by row, with the row numbers and column letters of each file.

| Color | Meaning |
| --- | --- |
| Red and green | An edited cell, before and after. The rest of its row is lightly colored |
| Red with hatching on the right | A removed row or column |
| Green with hatching on the left | An added row or column |
| Orange | Worth checking, like a total that was typed over. Hover over the cell to see why |
| Blue | A formula result that changed because of the other edits |

**Next change** walks through the edits and the status bar says what each one was. **Hide or show unchanged rows** leaves only the header and the changes. **List of changes** shows everything in one table.

Good to know:

- The comparison is a new workbook, so yours stays as it is. Close it when you're done, or save it to send to someone.
- Edits you haven't saved yet are compared too.
- If the sheets are too wide to fit next to each other, each version gets its own scroll bar for going sideways.
- In very large sheets, unchanged rows are left out. A table of 60,000 rows and 10 columns takes about a minute.
- As with many Excel macros, comparing can clear the undo history.

## Command line

After [installation](#install), run this from the project folder with the [sample budgets](samples/).

```sh
diff4xlsx samples/budget_old.xlsx samples/budget_new.xlsx -o changes.xlsx
```

Here's part of the output. Open `changes.xlsx` to see both budgets side by side with every change in color.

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

**v0.2.1** — Excel for Mac can retry online-only OneDrive files and compare an older workbook from a OneDrive or SharePoint link.

**v0.2.0** — A Compare tab inside Excel for Windows and Mac. `-o` now saves both versions side by side instead of a plain report, and `--open` opens them.

**November 22, 2026 · v0.1.0** — First release with spreadsheet and VBA comparisons, terminal output, Excel reports and JSON.

## Install

### Standalone downloads

Open [Releases](https://github.com/teiyo-o/diff4xlsx/releases/latest) on GitHub, expand **Assets** and download the file for your computer. No Python installation is needed.
For the Excel add-in, follow [In Excel](#in-excel). For the CLI, open a terminal in the download folder and run the commands for your platform.

| Platform | File |
| --- | --- |
| Excel for Windows | `diff4xlsx-for-excel.exe` ([how to use it](#in-excel)) |
| Excel for Mac · Apple silicon | `diff4xlsx-for-excel-macos-arm64.zip` ([how to use it](#in-excel)) |
| Excel for Mac · Intel | `diff4xlsx-for-excel-macos-x64.zip` ([how to use it](#in-excel)) |
| Windows x64 command | `diff4xlsx-windows-x64.exe` |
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

You can also install the release wheel directly with `pipx install ./diff4xlsx-0.2.1-py3-none-any.whl`.

### Docker · all platforms

From the project folder, build the image and mount the current directory as `/files`.
These commands work in PowerShell, Bash and Zsh.

```sh
docker build -t diff4xlsx .
docker run --rm -v "${PWD}:/files:ro" diff4xlsx samples/budget_old.xlsx samples/budget_new.xlsx
```

To save a side-by-side comparison, remove `:ro` and append `-o changes.xlsx`. On Linux, add
`--user "$(id -u):$(id -g)"` after `--rm` if the container needs your user ID to write the file.

## Examples

| Task | Command |
| --- | --- |
| Compare two workbooks | `diff4xlsx old.xlsx new.xlsx` |
| Match rows by a specific header | `diff4xlsx samples/employees_old.csv samples/employees_new.csv --key "Employee ID"` |
| Review a change of file format | `diff4xlsx samples/budget_old.xlsx samples/budget_new.ods` |
| Show full VBA changes | `diff4xlsx samples/macros_old.bas samples/macros_new.bas --all` |
| Save both versions side by side | `diff4xlsx old.xlsx new.xlsx -o review.xlsx` |
| Open them right away | `diff4xlsx old.xlsx new.xlsx --open` |
| List all options | `diff4xlsx --help` |

## File formats

| Input | What gets compared |
| --- | --- |
| Excel workbooks and templates (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`) | Sheets, rows, columns, values, formulas and embedded VBA where present |
| Excel `.xls` and `.xlsb` | Saved cell results only for formulas. The Excel add-in compares their formulas too |
| OpenDocument `.ods` and Excel 2003 XML | Spreadsheet data and formulas |
| CSV, TSV, delimited text and HTML tables | Table values. Against a multi-sheet workbook, only the closest matching sheet is used |
| Excel add-ins (`.xlam`) | VBA only when comparing two add-ins |
| Exported VBA (`.bas`, `.cls`, `.frm`, `.vba`) | Source code from two exported files |

Save a decrypted copy of password-protected workbooks before comparing them.
Formatting changes and charts are not compared.
Formula results come from the saved files. Recalculate and save in your spreadsheet editor if those results may be stale.

## Automation

```sh
diff4xlsx old.xlsx new.xlsx --json > changes.json
```

JSON includes dependent formula changes. Diagnostics go to standard error, so the output file contains only JSON on a successful comparison.

| Exit code | Meaning |
| --- | --- |
| `0` | No differences |
| `1` | Differences found, including when a comparison was saved successfully |
| `2` | Invalid arguments or a file error |
