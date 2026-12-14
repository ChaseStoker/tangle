# Access fixtures

Realistic Access databases for testing Tangle's Access support and trying it by hand. Drop a folder onto the app, together with the Excel files the databases link to, to see the whole flow.

Regenerate with `npm run fixtures:access` (needs Java 11 or later). It downloads [Jackcess](https://jackcess.sourceforge.io/) 4.0.8 (Apache 2.0) and its two dependencies from Maven Central, checks their SHA-256, and runs `Generate.java`. The files are not byte-identical between runs: Access files carry page timestamps.

Jackcess writes tables, rows and links to other Access files. It cannot save queries, so `Generate.java` writes them the way Access does: a row in `MSysObjects` (Type 5, the query type in Flags) and the rows of `MSysQueries` that hold the query's parts. Excel, text and ODBC links are `MSysObjects` rows too. The generator then opens each file again and asks Jackcess for every query's SQL; `expected-sql.txt` is that output, and `access.test.ts` checks Tangle rebuilds the same SQL.

## The sets

| Folder | Files | What it is |
| --- | --- | --- |
| `claims-system/` | 2 | A claims system split into a back end (`Claims_BE.accdb`, the data) and a front end (`Claims_FE.accdb`, linked tables, local work tables and 16 queries). The front end also links two sheets of `../../models/actuarial-reserving/Claims-Data.xlsx`. |
| `membership/` | 1 | `Membership.mdb`, an Access 2000 format member list with a link to an old `.xls` |
| `gl-warehouse/` | 1 | `GL_Warehouse.accdb`, a month-end loader: SQL Server tables over ODBC, a CSV drop and an Excel export into staging, then numbered delete, append and update steps into a fact table |
| `large/` | 1 | `Reporting_Large.accdb`: 40 tables and 300 queries in six layers of reports on reports |

## What each feature is exercised by

| Feature | Where |
| --- | --- |
| Select queries with INNER and LEFT joins, nested joins | `qryOpenClaims`, `qryIncurred`, `07_qryJournalMapped` |
| Queries built on queries | `qryIncurred` → `qryUltimate` → `qapp_ClaimSummary` |
| Table aliases | `qryLatestReserve`, `qryClaimNotes_Recent`, `Donors Who Are Members` |
| Names with spaces | `Claim Notes`, `Active Members`, `Unpaid Dues` |
| Subqueries in WHERE and in a column | `qryLatestReserve`, `qryLargeLosses`, `qryUnmappedAccounts`, `qryBankRec`, `Deactivate Lapsed` |
| Domain functions (`DLookUp`, `DSum`, `DCount`) | `qryUltimate`, `qryLargeLosses`, `qupd_ReserveLoad`, `09_app_logLoad` |
| Union and crosstab queries | `qryAllTransactions_Union`, `qryIncurredByYear_Crosstab` |
| Append (SELECT and VALUES), update, delete, make-table | `qapp_*`, `qupd_ReserveLoad`, `qdel_ClaimSummary`, `qmak_ClosedClaimsArchive`, the numbered GL steps |
| A make-table target that does not exist yet | `tblClaimArchive_2025` |
| Data flowing in a loop (reserve load feeds the summary that updates it) | `qupd_ReserveLoad` and `qapp_ClaimSummary` |
| Tables in another database: `INSERT INTO ... IN 'path'`, `FROM [path].table` | `qapp_ArchiveToHistory`, `qryBudgetFile` |
| Parameter queries, TOP, DISTINCT | `qryLargeLosses`, `Unpaid Dues`, `qryClaimNotes_Recent`, `Active Members` |
| Pass-through queries (`EXEC` and a SELECT) and a data-definition query | `qptGLTrialBalance`, `qptOpenPOs`, `qddl_IndexFact` |
| Links to Access, Excel (sheet and range), `.xls`, CSV and ODBC | `Claims_FE.accdb`, `Membership.mdb`, `GL_Warehouse.accdb` |
| A hidden form record source query (`~sq_f...`), skipped | `~sq_ffrmClaim` |
