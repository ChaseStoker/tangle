# Model fixtures

Realistic, multi-sheet, multi-file Excel models for testing the parser and for trying Tangle by hand. Drop a whole folder onto the app to see how the files connect.

Regenerate with `npm run fixtures:models`. The output is deterministic: the same code writes byte-identical files. `xlsx-writer.ts` writes the OOXML directly instead of using SheetJS, because SheetJS cannot write tables or external-link parts and the files should look like the ones Excel saves:

- external references stored as `[1]Sheet!A1`, with the file name in `xl/externalLinks/`;
- filled blocks stored as shared formulas, plus one array formula;
- `_xlfn.` prefixes on newer functions (`XLOOKUP`, `LET`, `LAMBDA`, `FILTER`, `ANCHORARRAY`);
- `fullCalcOnLoad`, so Excel computes every value when a file is opened (opening one will ask about updating links).

`manifest.json` lists each file's sheet, formula, table and name counts. `tests/unit/models.test.ts` checks the parser reads every formula, asserts the key references, and records the full result in `tests/golden/models.txt`.

## The sets

| Folder | Files | What it is |
| --- | --- | --- |
| `actuarial-reserving/` | 4 | P&C loss reserving: claim ledger and triangles, assumptions, a chain-ladder / Bornhuetter-Ferguson / Cape Cod model with discounting, and board exhibits |
| `life-pricing/` | 3 | 20-year term life pricing: mortality tables, lapse and expense assumptions, decrements, cash flows, reserves and a profit test |
| `three-statement/` | 4 | Corporate model: drivers, a linked income statement, balance sheet and cash flow with a debt schedule, a DCF, and a board pack |
| `annual-budget/` | 3 | FY budget with a sheet per month, quarters and full year, actuals from a GL export, and a variance report |
| `group-consolidation/` | 26 | Group consolidation of 24 subsidiaries' trial balances with FX rates and intercompany eliminations |
| `large/` | 1 | Loan portfolio projected over 36 monthly sheets: about 116,000 formulas (#31) |

For a bigger portfolio, `TANGLE_LARGE_LOANS=5000 node tests/fixtures/models/generate.ts --large-only` writes one to the system temp folder without touching the committed files.

## What each feature is exercised by

| Feature | Where |
| --- | --- |
| Cross-sheet references, quoted sheet names with spaces, `&` and `'` | every set; `'Shareholders'' Equity'!C9` and `'PP&E Schedule'` in three-statement |
| External references by link index, quoted and unquoted | every set except large |
| More than 20 external links (B4) | `Group-Consolidation.xlsx` links 25 files |
| 3D references `Jan:Dec!C5`, `Q1:Q4!C12` | `Budget-FY2026.xlsx`, `Actuals-FY2026.xlsx` |
| External 3D reference `[1]Jan:Dec!H5` | `Variance-Report.xlsx`, YTD Variance |
| Quoted 3D reference `'Month 01:Month 36'!C402` | `Loan-Portfolio-Large.xlsx`, Summary |
| Workbook names, names used in other sheets | every set |
| Sheet-scoped names, one name in many scopes (B3) | `MonthNum` on each budget month; `Tail` in reserving `Assumptions.xlsx` |
| Names defined by formulas (B2): `OFFSET`, `YEAR`, arithmetic | `LedgerAY`, `ValYearA`, `NetDebt` |
| Constant names and `LAMBDA` names | `Trend`, `ValYear`, `PV_Factor` |
| Names that point into another workbook | `LOB`, `ValYear` (reserving), `TaxRate` and friends (three-statement) |
| External defined names `[1]!Name` | `Board-Exhibits.xlsx`, `DCF-Valuation.xlsx`, `Reserving-Model.xlsx` |
| Excel tables and structured references: `T[Col]`, `T[[#This Row],[Col]]`, `T[[#Data],[Col]]`, calculated columns | `ClaimsLedger`, `TailFactors`, `SelectFactors`, `CommissionScale`, `PeerComps`, `Staff`, `GL`, `EntityList`, `Map`, `Loans` |
| `OFFSET`, `INDIRECT` (local and into other workbooks), `INDEX`/`MATCH`, `CHOOSE`, `LOOKUP`, `XLOOKUP`, `SUMIFS`, `COUNTIFS`, `SUMPRODUCT` | reserving, budget, variance report |
| Whole-column references `Ledger!B:B` | `Claims-Data.xlsx`, entity files |
| Array constants `{0.5,1.5,...}`, an array formula, a spill reference | `DCF-Valuation.xlsx`, `Term-Pricing.xlsx` |
| Circular references within a file and across files | interest/revolver loop in `Operating-Model.xlsx`; `Operating-Model.xlsx` ↔ `Board-Pack.xlsx` |
| Ref-like text inside string literals | `Variance-Report.xlsx`, Commentary |
| Hidden and very hidden sheets | `_Calc` in `Reserving-Model.xlsx` |
| Sheets named like cells (`Q1`, `Q4`) inside shared formulas | `Budget-FY2026.xlsx`, Full Year row 15 |
