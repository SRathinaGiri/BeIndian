# Build tools

Rebuild the add-in from the sources in `src/` on a Windows PC with Excel and Python 3.

One-time Excel setting: **File > Options > Trust Center > Trust Center Settings > Macro Settings >
Trust access to the VBA project object model**.

## Release build

```powershell
pwsh tools\build_release.ps1
```

This takes the newest `dist\BeIndian_Excel_Addin_Source_v*.xlsm` as the base. It applies all
of `src\forms` and `src\vba`, writes the ribbon from `src\customUI`, runs the automated tests
and, only if they pass, saves `dist\BeIndian_Excel_Addin_Source_v<version>.xlsm` and
`dist\BeIndian_Excel_Addin_v<version>.xlam`. The version comes from `manifest\version.json`
and must match `BI_VERSION` in `src\vba\modBI_Core.bas`.

| Option | Use |
|---|---|
| `-SkipModules modBI_Forensics` | Keep a module as it is in the base workbook (e.g. it has unfinished edits). |
| `-AllowDirty` | Trial build with uncommitted changes in `src\`. Not for a release. |
| `-SkipTests` | Build without running the tests. |
| `-SyncFrx` | Copy form layouts (`.frx`) back into `src\forms` after the build added controls. |
| `-BaseXlsm <path>` | Start from a different workbook. |

The help workbook in `dist\` is maintained by hand.

## Argument help text

The help panel and tooltips in each function form come from `analysis\param_help.csv`
(one row per argument plus an `out` row for the Output box). After editing it, Excel's CSV
format is fine, run:

```powershell
python -I tools\forms_sync.py
```

and then build. `|` and `"` are not allowed in the CSV text.

## Adding a function form

1. Write the function in a module under `src\vba` (with the `'/** Description / Parameters / Returns */` block).
2. Add the form to `NEW_FORMS` in `tools\forms_sync.py` and its rows to `analysis\param_help.csv`, then run `forms_sync.py`.
3. Add `BI_Tool_Form_Fnnn` to `modBI_DedicatedForms.bas`, an entry to `BI_LauncherFunctionList` in `modBI_Launcher.bas`, and a ribbon button + icon in `src\customUI`.
4. Build with `-SyncFrx` once so the new form's layout is saved in `src\forms\generated`.

## Tests

`tools\tests\run_tests.ps1 -BuiltXlsm <xlsm> -WorkDir <temp dir>` runs on a throwaway copy using
synthetic data. It checks every form's controls and help panel, and drives the main forms
and formulas with values checked by hand. It cannot check RefEdit drag-select, the help panel
updating on focus, or how the ribbon looks; check those by hand before a release.
