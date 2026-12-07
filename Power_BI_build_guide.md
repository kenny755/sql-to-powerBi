# LTA report in Power BI - build guide (one query)

## Load the data (once)
1. Open `LTA_PowerBI_ONE_QUERY.sql`. **No date change is needed**: it finds the latest loaded month itself (the same check the notebook uses). Optional: to force a month, replace `NULL` in the first statement with a date like `'2026-11-01'`; `Snapshots` (default 14) is there too.
2. Power BI Desktop > Get data > SQL Server > enter server and database > Advanced options > paste the whole file into the SQL statement box > set Command timeout to 60 minutes > OK > Load.
3. Rename the query `lta_facts`. That table feeds pages 1, 5, 7-12 (all the aggregate pages).
4. Repeat steps 1-2 with `LTA_PowerBI_ACCOUNTS_QUERY.sql` and rename it `lta_accounts`. That table feeds pages 2, 3-4 and 6 (the account lists). It is a second query on purpose: it holds account numbers, the first does not.

## The table
One tidy table. `Section` says what a row is; the other columns are filled only where they apply.

| Section | Rows are | Columns used | Report pages |
|---|---|---|---|
| LTA | Out / Held <=12m / Held 13-24m / Held 25m+ / In per month | MonthStart, Basis (MIA/ATBR), Band, SortOrder, Cases, Balance | 1, 7 |
| Movements | 1+/3+/6+ MIA (and ATBR), 3/6/12/24 months, Out/Held/In | MonthStart, Basis, Definition, Months, Measure, Cases | 8-10, 12 |
| Book | aged mortgage book (accounts at least 3 years old with a balance) | MonthStart, Cases (= accounts), Balance | rate denominator |
| RAG | Red/Amber/Green cases by time held | MonthStart, HeldGroup, Rating, Cases | 11 |
| Forecast | next three months, Held/In/Out | MonthStart (snapshot), ForecastMonth, Measure, Cases, Balance | 5 |

`Out` cases are negative. `Out` balance is stored positive, as in the SAS summary.

## One extra table: the month list (create in Power BI, no SQL)
Modeling > New table:
```
dim_month = SUMMARIZE ( lta_facts, lta_facts[MonthStart] )
```
Then add a column `MonthLabel = FORMAT ( dim_month[MonthStart], "mmm-yy" )`, and sort it by `MonthStart` (Column tools > Sort by column). Do not mark it as a date table: Power BI rejects it because the table has one row per month, not per day, and the report does not need it. Relate `dim_month[MonthStart]` (one) to `lta_facts[MonthStart]` (many). Sort `Band` by `SortOrder`.

## Measures (Home > New measure)
```
Total Cases    = SUM ( lta_facts[Cases] )      -- NOT named Cases: that is already a column name
Balance £m     = DIVIDE ( SUM ( lta_facts[Balance] ), 1000000 )

-- LTA pages (1 and 7): add a visual-level filter Section = "LTA", Basis from the slicer
LTA Cases      = CALCULATE ( [Total Cases], lta_facts[Section] = "LTA" )
LTA Total      = CALCULATE ( [Total Cases], lta_facts[Section] = "LTA", lta_facts[Band] <> "Out" )
LTA Balance £m = CALCULATE ( [Balance £m], lta_facts[Section] = "LTA" )
LTA Bal Signed £m = IF ( SELECTEDVALUE ( lta_facts[Band] ) = "Out", -[LTA Balance £m], [LTA Balance £m] )   -- plots Out below zero

-- Other definitions (pages 8-10) and net change (page 12)
In     = CALCULATE ( [Total Cases], lta_facts[Section] = "Movements", lta_facts[Measure] = "In" )
Held   = CALCULATE ( [Total Cases], lta_facts[Section] = "Movements", lta_facts[Measure] = "Held" )
Out    = CALCULATE ( [Total Cases], lta_facts[Section] = "Movements", lta_facts[Measure] = "Out" )
Aged Book = CALCULATE ( [Total Cases], lta_facts[Section] = "Book" )     -- not filtered by Definition/Months, so use REMOVEFILTERS if a slicer on them is present:
Rate   = DIVIDE ( [Held] + [In], CALCULATE ( [Aged Book], REMOVEFILTERS ( lta_facts[Definition], lta_facts[Months], lta_facts[Basis] ) ) )
Net Change = [In] + [Out]
Net Change 3m Avg = AVERAGEX ( DATESINPERIOD ( dim_month[MonthStart], MAX ( dim_month[MonthStart] ), -3, MONTH ), [Net Change] )

-- RAG (page 11)
RAG Cases = CALCULATE ( [Total Cases], lta_facts[Section] = "RAG" )
RAG %     = DIVIDE ( [RAG Cases], CALCULATE ( [RAG Cases], ALLEXCEPT ( lta_facts, lta_facts[MonthStart], lta_facts[HeldGroup] ) ) )

-- Forecast (page 5)
Fc Cases      = CALCULATE ( [Total Cases], lta_facts[Section] = "Forecast" )
Fc Balance £m = CALCULATE ( [Balance £m], lta_facts[Section] = "Forecast" )
```
The `Forecast` rows are for the latest month only. Use `lta_facts[ForecastMonth]` on the axis and `Measure` as the legend. Held + In + Out = the month total shown on the bar.

## Page by page
| Page | Visual | Fields |
|---|---|---|
| Overview | Cards + stacked column + RAG bar | `LTA Total`, `In`, `Out` for the selected month; columns Month x `Band` with `LTA Cases`; RAG column from `RAG Cases` |
| LTA by band (MIA, page 1) / (ATBR, page 7) | Stacked column + matrix | Axis `MonthLabel`, legend `Band`, values `LTA Cases` (accounts) or `LTA Bal Signed £m` (balances); slicer `Basis` |
| Other definitions (8-10) | Column + line | Axis `MonthLabel`, legend `Measure` (Out/Held/In), values `Cases` filtered Section=Movements; line `Rate` on secondary axis; slicers `Definition` and `Months` |
| Held by RAG (11) | Stacked and 100% stacked column | Axis `MonthLabel`, legend `Rating`, values `RAG Cases`; one visual per `HeldGroup` (or small multiples on `HeldGroup`) |
| Net change (12) | Line | Axis `MonthLabel`, values `Net Change` and `Net Change 3m Avg`; slicers `Definition` and `Months` |
| 3-month forecast (5) | Two stacked columns | Axis `ForecastMonth`, legend `Measure`, values `Fc Cases` and `Fc Balance £m` |

## Account lists (pages 2, 3-4, 6) - table `lta_accounts`
One row per account per list. `ListName` says which list; `RowNo` is the report's sort order inside each list (sort the table visual by `RowNo` ascending). Columns that don't apply to a list are blank.
| Page | Visual (table) | Filter `ListName` = | Suggested columns |
|---|---|---|---|
| 2 top | Rolled in to LTA | `LTA_In` | AccountNumber, Lender, Rating, MIA, LTV, Bal1, Arr1, ATBR, HPI_Region |
| 2 bottom | Rolled out of LTA | `LTA_Out` | same as above |
| 3-4 | Held (all accounts held in LTA) | `Held` | AccountNumber, HeldGroup, LTADur, Rating, MIA, LTV, Bal1, Arr1, Litigation, EvictionDate, PossessionDate |
| 6 top | Expected to roll in | `NextRoll_In` | AccountNumber, Group, ExpMIA1-3, Bal1, Arr1, CMS_Current, CMS_Next, M6PDur |
| 6 bottom | Expected to roll out | `NextRoll_Out` | same as above |

Use one table visual per list with a visual-level filter on `ListName`. Restrict this report (or this page set) to people allowed to see account numbers. No measures are needed for the lists; use the columns directly (Don't summarise on numeric columns).

## Checks you can do yourself
1. Pick one month and compare the LTA cases and balances per band with page 1 of the Word report.
2. Compare the three forecast months (Held, In, Out) with page 5.
3. Count rows per `ListName` in `lta_accounts` and compare with the list lengths in the notebook's Report Summary / LTA List output.
4. Compare one `Definition` x `Months` combination (for example 6+, 12 months) with page 10.
4. The `Rate` assumes held + in as a share of the aged book; confirm it against your current rate line.
