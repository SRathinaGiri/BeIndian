# Be Indian – Excel Audit Tool

**100 ready-to-use Excel functions for auditors, forensic accountants and finance professionals, with an Indian flavour.**

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![ICAI CA PracTo](https://img.shields.io/badge/ICAI-CA%20PracTo%20(Aug%202026)-blue.svg)](https://cmp.icai.org/ca-practo-archive/)

Be Indian brings many Computer Aided Audit Tool (CAAT) features — the kind you'd normally get from dedicated tools like IDEA or ACL — into plain Microsoft Excel. It comes in **two editions** with the same `BI_` function set:

| | **LAMBDA Template** | **Excel Add-in** |
|---|---|---|
| **File** | [`BeIndian2.0.xltx`](BeIndian2.0.xltx) | [`ExcelAddin/dist/BeIndian_Excel_Addin_v1.1.0.xlam`](ExcelAddin/dist/BeIndian_Excel_Addin_v1.1.0.xlam) |
| **Version** | 2.0 (25 October 2023) | 1.1.0 (20 October 2026) |
| **Built with** | `LAMBDA`, `LET` and dynamic arrays; no macros | VBA user-defined functions plus a **BeIndian** ribbon tab with input forms |
| **Excel needed** | Microsoft 365 or Excel 2024 (Excel 2021 and earlier lack `LAMBDA`/`VSTACK`) | Excel 2019, 2021 or Microsoft 365, **on Windows** |
| **Best for** | Formula-first users on Microsoft 365, including Excel for Mac/web | Users on older Excel, or who prefer ribbon buttons and forms to typing formulas |

> ⚠️ **Use one edition at a time.** Both use the same `BI_` names. If the template and the add-in are open in the same Excel session, Excel may resolve a formula to the template's LAMBDA instead of the add-in's VBA function, which makes results confusing.

**Author:** CA S. Rathinagiri  **License:** [MIT](LICENSE)

![BeIndian Excel Add-in](ExcelAddin/ScreenShots/BeIndianCollection.jpg)

---

## Featured in ICAI's CA PracTo

The add-in is listed as **"BeIndian Audit Utility (Excel Add-in)"** in the [CA PracTo archive](https://cmp.icai.org/ca-practo-archive/) (August 2026) of the Committee for Members in Practice (CMP), ICAI. CA PracTo is the CMP's initiative for sharing free practice tools with members, each with a practical session and a Q&A session.

| | |
|---|---|
| Download (CMP's Google Drive) | [BeIndian folder](https://drive.google.com/drive/folders/1D-3omS0O-bKFXRE5KKFdXBCj23K454b4?usp=drive_link) |
| Practical session, 19 August 2026 | [Watch on ICAI TV](https://icaitv.com/video/ca-practo-practical-session-on-be-indian-utility-19th-august-2026) |

---

## What's in this repository

```
BeIndian/
├── BeIndian2.0.xltx          # LAMBDA template: the BI_ function library + a demo/help sheet for each function
├── BeIndian2.0.pdf           # Full user guide (115 pages): syntax, parameters and a worked example for every function
├── LICENSE                   # MIT
├── ExcelAddin/               # VBA Excel Add-in edition (merged from the former BeIndian-ExcelAddin repo)
│   ├── dist/                 # Ready-to-install .xlam, source .xlsm and help workbook
│   ├── src/                  # Exported VBA modules, UserForms and ribbon XML/icons
│   ├── tools/                # Release build script and automated tests
│   ├── output/pdf/           # Installation guide (PDF)
│   ├── ScreenShots/          # Ribbon and form screenshots
│   ├── BeIndian_Help.xlsx    # Help workbook with a worked example for every function
│   ├── manifest/, analysis/  # Version metadata and port-verification artefacts
│   └── README.md             # Add-in details: layout, usage, verification status
└── PowerBI/
    └── YouTubeSeries/        # Companion files for the "Be Indian" YouTube series
        ├── BeIndian_002.pbix … BeIndian_005.pbix
        ├── Financial_Model_Data.xlsx
        ├── Playlist.txt      # Links to each episode
        └── SampleData/       # Practice datasets (orders, masters, Superstore, financial model)
```

---

## Getting started: Excel Add-in (Excel 2019 and later, Windows)

1. Download [`ExcelAddin/dist/BeIndian_Excel_Addin_v1.1.0.xlam`](ExcelAddin/dist/BeIndian_Excel_Addin_v1.1.0.xlam).
2. **Unblock it first:** right-click the file → **Properties** → tick **Unblock** → **OK**. Windows blocks macros in downloaded files otherwise.
3. In Excel: **File → Options → Add-ins** → *Manage:* **Excel Add-ins** → **Go…** → **Browse…** → select the `.xlam` → make sure it is ticked → **OK**.
4. A **BeIndian** tab appears on the ribbon.

To use it, select your input range and click a ribbon button. The form fills in the input from your selection, and by default writes output one column to the right; tick **New sheet** to leave the source sheet untouched. For Altman, Beneish, Ohlson and Piotroski, create the score template first, fill in the values, then run the calculation. Most functions can also be typed straight into cells as `=BI_...` formulas.

A step-by-step guide with screenshots is in [`ExcelAddin/output/pdf/BeIndian_Excel_Addin_Installation_Guide_v1.0.0.pdf`](ExcelAddin/output/pdf/BeIndian_Excel_Addin_Installation_Guide_v1.0.0.pdf). For details, see [`ExcelAddin/README.md`](ExcelAddin/README.md).

---

## Getting started: LAMBDA Template (Microsoft 365 / Excel 2024)

You can use the template in two ways:

### 1. Start a new workbook from the template
1. Download `BeIndian2.0.xltx`.
2. Double-click it. Excel opens a **new, untitled workbook** with all the `BI_` functions already loaded.
3. Work in the `BI_Sheet` (rename it if you like, or add your own sheets).
4. Save. Excel will ask for a new file name — save it as a normal `.xlsx`.

### 2. Add the functions to a workbook you already have
1. Open the template and your existing workbook side by side.
2. Right-click the `BI_Sheet` tab → **Move or Copy…** → pick your workbook → tick **Create a copy**.
3. The sheet brings all the `BI_` functions with it.
4. Delete the copied sheet if you don't need it — **the functions stay** in your workbook.

### Using a function
Every function starts with `BI_`, but you don't have to type the prefix — type `=Altman` and Excel's IntelliSense suggests `BI_AltmanZScore`.

```excel
=BI_IndianNum2Word(165465465)
→ Sixteen Crores Fifty Four Lakhs Sixty Five Thousand Four Hundred and Sixty Five

=BI_IsValidPAN(B12)                       → TRUE / FALSE
=BI_FinancialYear(,,B12)                  → 2023-24  (Indian FY, 1 April – 31 March by default)
=BI_BenfordLaw_FirstDigit(Ledger[Amount]) → First-digit test table: actual vs expected frequencies
=BI_Describe(SalesTable[Sales])           → Descriptive statistics summary
=BI_MUS_SampleSize(0.15, 0.02, 0.05)      → Monetary Unit Sampling sample size
```

**Syntax convention** (used in the guide and the help sheets): required parameters are shown in red; optional parameters are in blue and in square brackets, and have defaults. For example:

```excel
=BI_BeginsWith(FindText, WithinText, [CaseSensitive])
```

Each function has its own sheet in the template, with the syntax, parameter descriptions and a worked example (formula cells highlighted in yellow). A **Home** sheet links to every function sheet. `=BI_About()` shows the version and author details. The worked examples are also in [`ExcelAddin/BeIndian_Help.xlsx`](ExcelAddin/BeIndian_Help.xlsx).

---

## Function reference

100 functions in 10 categories, available in both editions. See [`BeIndian2.0.pdf`](BeIndian2.0.pdf) for the full syntax and examples.

### Forensic Audit (23)
| Area | Functions |
|---|---|
| Benford's Law | `BI_BenfordLaw_FirstDigit`, `BI_BenfordLaw_SecondDigit`, `BI_BenfordLaw_ThirdDigit`, `BI_BenfordLaw_FirstTwoDigits`, `BI_BenfordLaw_FirstThreeDigits`, `BI_BenfordLaw_LastTwoDigits`, `BI_BenfordLaw_SecondOrder`, `BI_BenfordLaw_SummaryTest` |
| Bankruptcy / earnings-quality scores | `BI_AltmanZScore`, `BI_AltmanZScoreVariables`, `BI_BeneishMScore`, `BI_BeneishMScoreVariables`, `BI_OhlsonsOScore`, `BI_OhlsonsOScoreVariables`, `BI_PiotroskiFScore`, `BI_PiotroskiFScoreVariables` |
| Nigrini-style anomaly tests | `BI_RelativeSizeFactor`, `BI_RoundNumbersTest`, `BI_SameSameSameTest`, `BI_SameSameDifferentTest`, `BI_SubsetNumberDuplicationTest`, `BI_GEL1Test`, `BI_GEL2Test` |

### Audit Sampling (5)
`BI_AttributeUnitCount`, `BI_MUS_SampleSize`, `BI_MUS_ExtractSample`, `BI_MUS_Evaluate_OverStatement`, `BI_MUS_Evaluate_UnderStatement`

### Audit (8)
`BI_FindDuplicates`, `BI_FindMissingNumbers`, `BI_FindOneOf`, `BI_FindUnique`, `BI_FormulaList`, `BI_Fuzzy` (Levenshtein distance), `BI_IsValidPAN`, `BI_LuhnAlgorithm`

### Statistics (18)
`BI_Describe`, `BI_AnovaSingleFactor`, `BI_AnovaTwoFactorsWithoutReplication`, `BI_AnsCombeQuartet`, `BI_Correlation`, `BI_Covariance`, `BI_Regression`, `BI_ZScore`, `BI_Histogram`, `BI_MovingAverage`, `BI_ExponentialSmoothing`, `BI_Rank.Dense`, `BI_TopN`, `BI_BottomN`, `BI_TopPercent`, `BI_BottomPercent`, `BI_GenerateRandom`, `BI_GenerateRandomBetween`

### Financial (6)
`BI_EMISchedule`, `BI_FDRSchedule`, `BI_SLNSchedule`, `BI_WDVSchedule`, `BI_PaybackPeriod`, `BI_DiscountedPayback`

### Indian (4)
`BI_IndianNum2Word` (lakhs/crores), `BI_RupeeSymbol`, `BI_NetworkDays.Indian`, `BI_WorkDay.Indian`

### Date (10)
`BI_FinancialYear`, `BI_FinancialYearStart`, `BI_FinancialYearEnd`, `BI_Quarter`, `BI_QuarterStart`, `BI_QuarterEnd`, `BI_DateDif`, `BI_IsLeap`, `BI_MonthlyCalendar`, `BI_YearlyCalendar`

### Data (6)
`BI_Pivot`, `BI_Unpivot`, `BI_UnpivotExceptFirst`, `BI_Consolidate`, `BI_Summary`, `BI_RunningTotal`

### Array (8)
`BI_ArrayContains`, `BI_ArrayCountif`, `BI_ArrayFilter`, `BI_ArrayInArray`, `BI_ArrayMatch`, `BI_ASort`, `BI_ExactArray`, `BI_RowOccurence`

### Text (12)
`BI_BeginsWith`, `BI_EndsWith`, `BI_Contains`, `BI_ExtractNumbers`, `BI_ExtractText`, `BI_TextSplitByPositions`, `BI_Insert`, `BI_ReverseText`, `BI_WordCount`, `BI_IsCharAtoZ`, `BI_FillDown`, `BI_Num2Word`

---

## Video series (YouTube)

For the ICAI TV practical session on the add-in, see [Featured in ICAI's CA PracTo](#featured-in-icais-ca-practo) above.

Full playlist: <https://www.youtube.com/playlist?list=PLsWNJcEPVfiAblhgOAdMC_t1olzBva50t>

| # | Topic | Companion file |
|---|---|---|
| 001 | [Introduction and installation of Be Indian](https://www.youtube.com/watch?v=-C9iTESfFgA) | — |
| 002 | [The About function](https://www.youtube.com/watch?v=3Jnub-UtM-8) | `BeIndian_002.pbix` |
| 003 | [Altman Z-Score](https://www.youtube.com/watch?v=taP7h4GKtjA) | `BeIndian_003.pbix` |
| 004 | [Ohlson O-Score](https://www.youtube.com/watch?v=Qy94GNRlyJo) | `BeIndian_004.pbix` |
| 005 | [Descriptive Statistics](https://www.youtube.com/watch?v=pe2pInQr3-4) | `BeIndian_005.pbix` |

The `.pbix` files need **Power BI Desktop** (free). The datasets in `PowerBI/YouTubeSeries/SampleData/` are for practice: an order fact table, an order master, master data (Customers, Products, Places, Salespersons), a financial-model dataset and the Superstore sample.

---

## Why "Be Indian"?

Several functions are built for Indian conditions: the April–March financial year, lakh/crore number spelling, PAN validation, the ₹ symbol and Indian working-day calendars. The name also goes back to 2000, when the author first used it for an Excel add-in that spelled numbers the Indian way and formatted them with Indian comma grouping.

---

## Acknowledgements

- **Mark J. Nigrini**: almost all of the forensic-audit functions follow the algorithms in his book *Forensic Analytics*, including his work on Benford's Law.
- **Audit Monk**: Excel/VBA scripts and algorithms for auditors.
- **Mike "ExcelIsFun" Girvin**: Power Query and Power Pivot teaching.
- **Owen Price**: his Levenshtein-distance LAMBDA is used, with permission, in `BI_Fuzzy`.
- CA colleagues and students who suggested ideas.

---

## Feedback and contributions

Suggestions, bug reports and ideas for new functions are welcome. Open an [issue](../../issues) or write to **srathinagiri@gmail.com**.

---

## License and disclaimer

Released under the [MIT License](LICENSE). Be Indian is **free to use** and comes **with no warranties or guarantees of any kind**. Check every result before you rely on it for audit, forensic, tax or financial decisions. Professional judgement remains with the user.
