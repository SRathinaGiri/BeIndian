# Be Indian – Excel Audit Tool

**100 ready-to-use Excel LAMBDA functions for auditors, forensic accountants and finance professionals, with an Indian flavour.**

Be Indian is an Excel template (`.xltx`) that brings many Computer Aided Audit Tool (CAAT) features — the kind you'd normally get from dedicated tools like IDEA or ACL — into plain Microsoft Excel. It uses dynamic arrays, `LET` and `LAMBDA`, so there are **no macros, no add-ins and no VBA**: the functions are workbook-scoped named formulas that work like built-in Excel functions.

| | |
|---|---|
| **Version** | 2.0 (published 25 October 2023) |
| **Author** | CA S. Rathinagiri |
| **Requires** | Microsoft 365 Excel or Excel 2024 (needs `LAMBDA`, `LET`, `VSTACK` and dynamic arrays; Excel 2021 and earlier will not work) |
| **Cost** | Free |

---

## What's in this repository

```
BeIndian/
├── BeIndian2.0.xltx          # The template: the BI_ function library + a demo/help sheet for each function
├── BeIndian2.0.pdf           # Full user guide (115 pages): syntax, parameters and a worked example for every function
└── PowerBI/
    └── YouTubeSeries/        # Companion files for the "Be Indian" YouTube series
        ├── BeIndian_002.pbix … BeIndian_005.pbix
        ├── Financial_Model_Data.xlsx
        ├── Playlist.txt      # Links to each episode
        └── SampleData/       # Practice datasets (orders, masters, Superstore, financial model)
```

---

## Getting started

You can use the functions in two ways:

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

Each function has its own sheet in the template, with the syntax, parameter descriptions and a worked example (formula cells highlighted in yellow). A **Home** sheet links to every function sheet. `=BI_About()` shows the version and author details.

---

## Function reference

100 functions in 10 categories. See [`BeIndian2.0.pdf`](BeIndian2.0.pdf) for the full syntax and examples.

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

## Disclaimer

This template is **free to use** and comes **with no warranties or guarantees of any kind**. Check every result before you rely on it for audit, forensic, tax or financial decisions. Professional judgement remains with the user.
