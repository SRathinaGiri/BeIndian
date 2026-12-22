"""Keep the generated function forms in step with analysis/param_help.csv.

1. Creates any form listed in NEW_FORMS that does not exist yet, cloned from frmBI_F093
   (RefEdit fields + help panel). Existing forms are never overwritten.
2. Rewrites PARAM_HELP / OUTPUT_HELP in every src/forms/generated/frmBI_F*.frm from the CSV.

Edit the CSV (Excel is fine), run this, then run tools/build_release.ps1.
Usage: python -I tools/forms_sync.py [repo_root]
"""
from __future__ import annotations

import csv
import io
import re
import shutil
import sys
from collections import defaultdict
from pathlib import Path

REPO = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parents[1]
FORMS = REPO / "src" / "forms" / "generated"
CSV_PATH = REPO / "analysis" / "param_help.csv"
TEMPLATE = "frmBI_F093"

# form name -> (function, PARAM_LABELS, DESCRIPTION_TEXT). To add a function form: add an entry,
# add its rows to the CSV, a BI_Tool_Form_Fnnn sub in modBI_DedicatedForms, a launcher entry
# and a ribbon button (src/customUI).
NEW_FORMS = {
    "frmBI_F102": ("BI_TopNByCategory", "Data|ValueColumn|CategoryColumn|N|HasHeader",
                   "Returns the top N rows by value within each category, largest first. Categories appear in the order first found; rows tied with the Nth value are included."),
    "frmBI_F103": ("BI_ProductInterest", "Dates|Balances|PeriodEnd|AnnualRate|DayBasis|IgnoreNegative",
                   "Interest by the product method: each balance x days until the next date (last balance to PeriodEnd inclusive). Interest = total products x rate / day basis, rounded to 2 decimals. Negative balances are ignored unless IgnoreNegative is FALSE."),
    "frmBI_F104": ("BI_DebtorsFIFO", "Dates|Refs|Debits|Credits|AsOnDate|OnlyUnsettled",
                   "Bill-to-bill FIFO settlement of one debtor ledger: each receipt settles the oldest open bills first; excess receipts wait as advance for later bills. Shows each bill's settled amount, balance, status and days, then total outstanding and unadjusted advance."),
}


def read_csv_text(path: Path) -> str:
    raw = path.read_bytes()
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1252")   # CSV re-saved by Excel in the ANSI code page


def vba_const(name: str, parts: list[str]) -> str:
    if not parts:
        return f'Private Const {name} As String = ""\n'
    lines = [f'"{p}|" & _' for p in parts[:-1]] + [f'"{parts[-1]}"']
    return f"Private Const {name} As String = " + "\n    ".join(lines) + "\n"


def handlers(n: int) -> str:
    out = ["Private Sub txtOutput_Enter()\n    BI_ShowArgHelp 0\nEnd Sub",
           "Private Sub lblOutput_Click()\n    BI_ShowArgHelp 0\nEnd Sub"]
    for i in range(1, n + 1):
        out.append(f"Private Sub txtArg{i}_Enter()\n    BI_ShowArgHelp {i}\nEnd Sub")
        out.append(f"Private Sub lblArg{i}_Click()\n    BI_ShowArgHelp {i}\nEnd Sub")
    return "\n".join(out) + "\n"


def one(t: str, pattern: str, repl, name: str, flags: int = 0) -> str:
    new, n = re.subn(pattern, repl, t, flags=flags)
    if n != 1:
        raise SystemExit(f"{name}: expected one match for {pattern!r}, found {n}")
    return new


def read(path: Path) -> str:
    return path.read_bytes().decode("cp1252").replace("\r\n", "\n")


def write(path: Path, text: str) -> None:
    path.write_bytes(text.replace("\n", "\r\n").encode("cp1252"))


def create_new_forms() -> None:
    for form, (fn, labels, desc) in NEW_FORMS.items():
        if (FORMS / f"{form}.frm").exists():
            continue
        t = read(FORMS / f"{TEMPLATE}.frm").replace(TEMPLATE, form)
        t = one(t, r'Caption         =   "[^"]*"', f'Caption         =   "{fn}"', form)
        t = one(t, r'Private Const FUNCTION_NAME As String = "[^"]*"', f'Private Const FUNCTION_NAME As String = "{fn}"', form)
        t = one(t, r'Private Const PARAM_COUNT As Long = \d+', f'Private Const PARAM_COUNT As Long = {len(labels.split("|"))}', form)
        t = one(t, r'Private Const PARAM_LABELS As String = "[^"]*"', f'Private Const PARAM_LABELS As String = "{labels}"', form)
        t = one(t, r'Private Const DESCRIPTION_TEXT As String = "[^"]*"', f'Private Const DESCRIPTION_TEXT As String = "{desc}"', form)
        t = one(t, r"\nPrivate Sub txtOutput_Enter\(\).*\Z", "\n" + handlers(len(labels.split("|"))), form, flags=re.S)
        write(FORMS / f"{form}.frm", t)
        shutil.copyfile(FORMS / f"{TEMPLATE}.frx", FORMS / f"{form}.frx")
        print(f"created {form} ({fn}); the builder adds any argument boxes beyond the template's")


def refresh_help() -> None:
    help_rows: dict[str, list[str]] = defaultdict(list)
    labels_csv: dict[str, list[str]] = defaultdict(list)
    out_help: dict[str, str] = {}
    for line_no, r in enumerate(csv.DictReader(io.StringIO(read_csv_text(CSV_PATH))), start=2):
        for col in ("argument", "description", "example"):
            if "|" in r[col] or '"' in r[col]:
                raise SystemExit(f"{CSV_PATH.name} line {line_no}: '|' and '\"' are not allowed in {col}")
        text = f"{r['description']}  Example: {r['example']}"
        if r["arg_no"] == "out":
            out_help[r["function"]] = text
        else:
            help_rows[r["function"]].append(text)
            labels_csv[r["function"]].append(r["argument"])

    changed = 0
    seen = set()
    for path in sorted(FORMS.glob("frmBI_F*.frm")):
        raw = read(path)
        fn = re.search(r'FUNCTION_NAME As String = "([^"]*)"', raw).group(1)
        seen.add(fn)
        labels = [x for x in re.search(r'PARAM_LABELS As String = "([^"]*)"', raw).group(1).split("|") if x]
        if fn not in out_help:
            raise SystemExit(f"{path.name}: {fn} has no rows in {CSV_PATH.name}")
        if labels != labels_csv[fn]:
            raise SystemExit(f"{path.name}: CSV arguments {labels_csv[fn]} do not match form labels {labels}")
        block = vba_const("PARAM_HELP", help_rows[fn]) + vba_const("OUTPUT_HELP", [out_help[fn]])
        t = one(raw, r'Private Const PARAM_HELP As String = .*?\nPrivate Const OUTPUT_HELP As String = "[^\n]*"\n',
                lambda m: block, path.name, flags=re.S)
        if t != raw:
            write(path, t)
            changed += 1
    extra = sorted(set(out_help) - seen)
    if extra:
        print("warning: CSV rows without a form:", ", ".join(extra))
    print(f"help refreshed in {changed} form(s)")


if __name__ == "__main__":
    create_new_forms()
    refresh_help()
