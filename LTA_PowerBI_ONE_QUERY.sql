/* ==========================================================================================
   LTA - Power BI query (ONE query for the whole report): lta_facts
   Returns : one tidy table. Section says what each row is:
               LTA       Out / Held <=12m / Held 13-24m / Held 25m+ / In per month and Basis (MIA, ATBR): Cases, Balance      (report pages 1 and 7)
               Movements 1+/3+/6+ MIA (and ATBR) for 3/6/12/24 months, Measure Out/Held/In: Cases                                   (pages 8-10, 12)
               Book      aged mortgage book (accounts >= 3 years old with a balance): Cases = accounts, Balance                     (rate denominator)
               RAG       Red/Amber/Green cases by how long held (HeldGroup)                                                          (page 11)
               Forecast  next three months, Measure Held/In/Out, with ForecastMonth                                                  (page 5)
   Edit    : nothing is needed. The latest loaded month is found automatically. Optional: force a month by replacing NULL in the first statement;
             Snapshots (default 14 months) is also in the first statement.
   Load    : Power BI > Get data > SQL Server > Advanced options > paste this whole file in the SQL statement box;
             set Command timeout to 60 minutes. The last statement is the table Power BI loads.
   Not in this query: the account-level lists (pages 2-4, 6). They contain account numbers - see the separate list queries.
   ========================================================================================== */
SET NOCOUNT ON;

SELECT  COALESCE(CAST(NULL AS DATE)   /* OPTIONAL: replace NULL with a date such as '2026-11-01' to force a month; leave NULL to use the latest loaded month */
               , (SELECT TOP 1 DATEFROMPARTS(CAST(dm.CalendarMonthYear AS INT)/100, CAST(dm.CalendarMonthYear AS INT)%100, 1)
                  FROM   P_DW.dbo.dimMonth dm
                  WHERE  EXISTS (SELECT 1 FROM P_DW.dbo.factMortgageAccountMonthSS f WHERE f.FK_SnapshotDate = dm.PK_Month)
                  ORDER BY dm.CalendarMonthYear DESC)) AS LatestMonth
      , 14 AS Snapshots           /* how many monthly snapshots to return */
      , 48 AS RunWindow           /* SAS &max - do not change */
INTO    #p;

/* month list: offset 0 = latest month; enough months behind the oldest snapshot for the 48-month run window */
WITH n AS (
    SELECT 0 AS MonthOffset
    UNION ALL
    SELECT n.MonthOffset+1 FROM n CROSS JOIN #p p WHERE n.MonthOffset+1 < p.Snapshots+p.RunWindow-1
)
SELECT  n.MonthOffset
      , DATEADD(MONTH,-n.MonthOffset,p.LatestMonth) AS MonthStart
      , CAST(YEAR(DATEADD(MONTH,-n.MonthOffset,p.LatestMonth))*100+MONTH(DATEADD(MONTH,-n.MonthOffset,p.LatestMonth)) AS VARCHAR(6)) AS Yyyymm
INTO    #hmonths
FROM    n CROSS JOIN #p p
OPTION (MAXRECURSION 200);

/* ---- one pass over the fact table: one row per account per month (filters identical to the SAS) ---- */
SELECT  mo.MonthOffset
      , CASE WHEN lu.Allocated_AccountNumber IS NOT NULL THEN lu.Allocated_AccountNumber ELSE da.AccountNumber END AS AccountNumber
      , da.AccountStartDate
      , da.AccountEndDate
      , dm.BatchDate
      , fma.CapitalBalanceLive
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') AND fma.StandardArrearsAmount>0 THEN fma.StandardArrearsAmount
             WHEN dc.CompanyName IN ('Skipton Building Society') AND fma.ContractualArrearsAmount>0 THEN fma.ContractualArrearsAmount
             ELSE 0 END AS ArrAmt
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') THEN fma.StandardArrearsInMonths
             WHEN dc.CompanyName IN ('Skipton Building Society') THEN fma.ContractualArrearsInMonths END AS MIARaw
      , CASE WHEN das.AccountStatus='Possession' THEN 1 ELSE 0 END AS Pos
      , CASE WHEN dpd.CalendarYear*100+dpd.CalendarMonthNumber=dm.CalendarMonthYear THEN 1 ELSE 0 END AS RepLM
INTO    #hfm
FROM    P_DW.dbo.factMortgageAccountMonthSS fma
INNER JOIN P_DW.dbo.dimAccount da         ON fma.FK_Account = da.PK_Account
INNER JOIN P_DW.dbo.dimCompany dc         ON fma.FK_Company = dc.PK_Company
INNER JOIN P_DW.dbo.dimAccountStates das  ON fma.FK_AccountStates = das.PK_AccountStates
INNER JOIN P_DW.dbo.dimProduct dp         ON fma.FK_CurrentMortgageProduct = dp.PK_Product
INNER JOIN P_DW.dbo.dimMonth dm           ON fma.FK_SnapshotDate = dm.PK_Month
INNER JOIN #hmonths mo                     ON dm.CalendarMonthYear = mo.Yyyymm
LEFT JOIN  P_DW.dbo.dimDate dpd           ON fma.FK_PossessionDate = dpd.PK_Date
LEFT JOIN  P_ODS.reference.AHLNYMMigratedAccounts lu
       ON  da.AccountPool = lu.AHLNYM_PoolID AND da.AccountNumber = lu.AHLNYM_AccountNumber
WHERE   dc.CompanyName IN ('Skipton Building Society','Amber Homeloans Ltd','North Yorkshire Mortgages')
AND     da.AccountPool<>'DRC00001'
AND     da.AccountSubType='Primary'
AND     da.CurrentAccountClassification<>'Pure Commercial'
AND     da.AccountStartDate IS NOT NULL
AND     dp.ProductCode NOT IN ('MIN01','HOM10','HM120','HM121','HM122','HM123','HM124','HM125')
AND     (das.AccountStatus IN ('Live','Possession') OR
        (da.AccountEndDate IS NOT NULL AND YEAR(da.AccountEndDate)*100+MONTH(da.AccountEndDate)=dm.CalendarMonthYear));

/* month-level flags (the SAS Y/N columns as 1/0) */
SELECT  f.MonthOffset, f.AccountNumber, f.Pos, f.ArrAmt
      , CASE WHEN f.CapitalBalanceLive<=0 THEN 0 ELSE f.CapitalBalanceLive END AS Bal
      , CASE WHEN f.MIARaw>=1 THEN 1 ELSE 0 END AS M1P
      , CASE WHEN f.MIARaw>=3 THEN 1 ELSE 0 END AS M3P
      , CASE WHEN f.MIARaw>=6 THEN 1 ELSE 0 END AS M6P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=0.8333 THEN 1 ELSE 0 END AS R1P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=2.4999 THEN 1 ELSE 0 END AS R3P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=4.9998 THEN 1 ELSE 0 END AS R6P
INTO    #hhist
FROM    #hfm f;

/* ---- unbroken runs ("islands") of consecutive flagged months per account and series.
   Lo..Hi = month offsets of the run. For a snapshot at offset S that is flagged, the SAS "Dur" is Hi-S+1 (months in the run back from S),
   capped at the 48-month window exactly as the SAS 48-character string was. ---- */
SELECT  g.AccountNumber, g.Series, MIN(g.MonthOffset) AS Lo, MAX(g.MonthOffset) AS Hi
INTO    #isl
FROM   (SELECT y.AccountNumber, y.Series, y.MonthOffset
             , y.MonthOffset - ROW_NUMBER() OVER (PARTITION BY y.AccountNumber, y.Series ORDER BY y.MonthOffset) AS Grp
        FROM  (SELECT DISTINCT h.AccountNumber, h.MonthOffset, s.Series
               FROM   #hhist h
               CROSS APPLY (VALUES ('M1P',h.M1P),('M3P',h.M3P),('M6P',h.M6P),('R1P',h.R1P),('R3P',h.R3P),('R6P',h.R6P)) s(Series,Flag)
               WHERE  s.Flag=1) y) g
GROUP BY g.AccountNumber, g.Series, g.Grp;

/* ---- snapshot population: every account present in each of the Snapshots months ---- */
SELECT  f.MonthOffset AS S, f.AccountNumber
      , f.Pos AS Repossessed, f.RepLM
      , CASE WHEN f.CapitalBalanceLive<=0 THEN 0 ELSE f.CapitalBalanceLive END AS Bal1
      , CASE WHEN x.AgeYears>=3 AND f.CapitalBalanceLive>0 THEN 1 ELSE 0 END AS Mature
      , CASE WHEN x.AgeYears>=3 AND f.CapitalBalanceLive>0 THEN f.CapitalBalanceLive ELSE 0 END AS MatureBal
      , h1.Bal AS Bal2          /* balance one month earlier (NULL if the account was not there) */
      , h1.Pos AS Pos2          /* possession flag one month earlier (NULL if the account was not there) */
INTO    #cs
FROM    #hfm f
CROSS JOIN #p p
CROSS APPLY (SELECT CASE WHEN f.AccountStartDate IS NULL OR f.AccountStartDate>f.BatchDate THEN 0
                         ELSE ROUND(CONVERT(FLOAT,(DATEDIFF(DAY,f.AccountStartDate,f.BatchDate)))/365,2) END AS AgeYears) x
LEFT JOIN #hhist h1 ON h1.AccountNumber=f.AccountNumber AND h1.MonthOffset=f.MonthOffset+1
WHERE   f.MonthOffset<p.Snapshots;

/* ---- Dur / DurPrev for every snapshot month: Dur = run starting at the snapshot month, DurPrev = run starting one month earlier ---- */
SELECT  c.S, c.AccountNumber
      , COALESCE(MAX(CASE WHEN i.Series='M1P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS M1PDur
      , COALESCE(MAX(CASE WHEN i.Series='M3P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS M3PDur
      , COALESCE(MAX(CASE WHEN i.Series='M6P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS M6PDur
      , COALESCE(MAX(CASE WHEN i.Series='R1P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS R1PDur
      , COALESCE(MAX(CASE WHEN i.Series='R3P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS R3PDur
      , COALESCE(MAX(CASE WHEN i.Series='R6P' AND i.Lo<=c.S   AND i.Hi>=c.S   THEN k.CHi-c.S+1 END),0) AS R6PDur
      , COALESCE(MAX(CASE WHEN i.Series='M1P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS M1PDurPrev
      , COALESCE(MAX(CASE WHEN i.Series='M3P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS M3PDurPrev
      , COALESCE(MAX(CASE WHEN i.Series='M6P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS M6PDurPrev
      , COALESCE(MAX(CASE WHEN i.Series='R1P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS R1PDurPrev
      , COALESCE(MAX(CASE WHEN i.Series='R3P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS R3PDurPrev
      , COALESCE(MAX(CASE WHEN i.Series='R6P' AND i.Lo<=c.S+1 AND i.Hi>=c.S+1 THEN k.CHi-c.S   END),0) AS R6PDurPrev
INTO    #hdur
FROM    #cs c
CROSS JOIN #p p
LEFT JOIN #isl i ON i.AccountNumber=c.AccountNumber AND i.Lo<=c.S+1 AND i.Hi>=c.S
CROSS APPLY (SELECT CASE WHEN i.Hi>c.S+p.RunWindow-1 THEN c.S+p.RunWindow-1 ELSE i.Hi END AS CHi) k
GROUP BY c.S, c.AccountNumber;

SELECT  c.*
      , d.M1PDur, d.M3PDur, d.M6PDur, d.R1PDur, d.R3PDur, d.R6PDur
      , d.M1PDurPrev, d.M3PDurPrev, d.M6PDurPrev, d.R1PDurPrev, d.R3PDurPrev, d.R6PDurPrev
      , CASE WHEN d.M6PDur>12 AND d.M6PDur<=24 AND c.Repossessed=0 THEN 'LT12M'
             WHEN d.M6PDur>24 AND d.M6PDur<=36 AND c.Repossessed=0 THEN '12_23M'
             WHEN d.M6PDur>36 AND c.Repossessed=0 THEN '24M_Plus' END AS HeldGroup
INTO    #core_h
FROM    #cs c
INNER JOIN #hdur d ON d.S=c.S AND d.AccountNumber=c.AccountNumber;

/* ---- movements for the other arrears definitions: 1+/3+/6+ MIA and ATBR, for 3/6/12/24 months, Out / Held / In ---- */
SELECT  c.S
      , v.Series
      , k.K AS Months
      , x.Kind AS Measure
      , COALESCE(SUM(x.Val),0) AS Cases
INTO    #fact_movements
FROM    #core_h c
CROSS APPLY (VALUES ('M1P',c.M1PDur,c.M1PDurPrev),('M3P',c.M3PDur,c.M3PDurPrev),('M6P',c.M6PDur,c.M6PDurPrev)
                  , ('R1P',c.R1PDur,c.R1PDurPrev),('R3P',c.R3PDur,c.R3PDurPrev),('R6P',c.R6PDur,c.R6PDurPrev)) v(Series,Dur,DurPrev)
CROSS JOIN (VALUES (3),(6),(12),(24)) k(K)
CROSS APPLY (VALUES ('In',   CASE WHEN v.Dur=k.K AND c.Repossessed=0 THEN 1 END)
                  , ('Held', CASE WHEN v.Dur>k.K AND c.Repossessed=0 THEN 1 END)
                  , ('Out',  CASE WHEN v.DurPrev>=k.K AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN -1 END)) x(Kind,Val)
GROUP BY c.S, v.Series, k.K, x.Kind;

/* ---- LTA (12+ months at 6+ MIA / 4.9998% ATBR): Out / Held <=12m / Held 13-24m / Held 25m+ / In, cases and balance.
   Out is -1 per case; its balance is the PRIOR month balance and is shown positive, exactly as the SAS summary. ---- */
SELECT  c.S
      , v.Basis
      , n.Band
      , n.SortOrder
      , COALESCE(SUM(n.Cnt),0) AS Cases
      , COALESCE(SUM(n.Bal),0) AS Balance
INTO    #fact_lta
FROM    #core_h c
CROSS APPLY (VALUES ('MIA',c.M6PDur,c.M6PDurPrev),('ATBR',c.R6PDur,c.R6PDurPrev)) v(Basis,Dur,DurPrev)
CROSS APPLY (VALUES
     ('Out',         1, CASE WHEN v.DurPrev>=12 AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN -1 END, CASE WHEN v.DurPrev>=12 AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN c.Bal2 END)
   , ('Held <=12m',  2, CASE WHEN v.Dur>12 AND v.Dur<=24 AND c.Repossessed=0 THEN 1 END,                CASE WHEN v.Dur>12 AND v.Dur<=24 AND c.Repossessed=0 THEN c.Bal1 END)
   , ('Held 13-24m', 3, CASE WHEN v.Dur>24 AND v.Dur<=36 AND c.Repossessed=0 THEN 1 END,                CASE WHEN v.Dur>24 AND v.Dur<=36 AND c.Repossessed=0 THEN c.Bal1 END)
   , ('Held 25m+',   4, CASE WHEN v.Dur>36 AND c.Repossessed=0 THEN 1 END,                              CASE WHEN v.Dur>36 AND c.Repossessed=0 THEN c.Bal1 END)
   , ('In',          5, CASE WHEN v.Dur=12 AND c.Repossessed=0 THEN 1 END,                              CASE WHEN v.Dur=12 AND c.Repossessed=0 THEN c.Bal1 END)) n(Band,SortOrder,Cnt,Bal)
GROUP BY c.S, v.Basis, n.Band, n.SortOrder;

/* ---- aged mortgage book (denominator of the rate lines): accounts >= 3 years old with a balance ---- */
SELECT  c.S, COUNT(*) AS Accounts, SUM(c.Mature) AS MatureAccounts, SUM(c.MatureBal) AS MatureBalance
INTO    #fact_book
FROM    #core_h c
GROUP BY c.S;

/* ---- RAG of the held LTA cases by time held (payment rating from the last 4-7 months of arrears; same rules as the SAS) ---- */
SELECT  q.S, q.AccountNumber, q.HeldGroup
      , MAX(CASE WHEN h.MonthOffset=q.S   THEN h.ArrAmt END) AS Arr1
      , MAX(CASE WHEN h.MonthOffset=q.S+1 THEN h.ArrAmt END) AS Arr2
      , MAX(CASE WHEN h.MonthOffset=q.S+2 THEN h.ArrAmt END) AS Arr3
      , MAX(CASE WHEN h.MonthOffset=q.S+3 THEN h.ArrAmt END) AS Arr4
      , MAX(CASE WHEN h.MonthOffset=q.S+4 THEN h.ArrAmt END) AS Arr5
INTO    #held_arr
FROM    #core_h q
INNER JOIN #hhist h ON h.AccountNumber=q.AccountNumber AND h.MonthOffset BETWEEN q.S AND q.S+4
WHERE   q.HeldGroup IS NOT NULL
GROUP BY q.S, q.AccountNumber, q.HeldGroup;

SELECT  a.S, a.HeldGroup, rt.Rating
INTO    #held_rating
FROM    #held_arr a
CROSS APPLY (SELECT COALESCE(a.Arr1,-1) AS A1, COALESCE(a.Arr2,-1) AS A2, COALESCE(a.Arr3,-1) AS A3, COALESCE(a.Arr4,-1) AS A4, COALESCE(a.Arr5,-1) AS A5) c
CROSS APPLY (SELECT (CASE WHEN c.A1>c.A2 THEN 1 ELSE 0 END) AS Det1, (CASE WHEN c.A2>c.A3 THEN 1 ELSE 0 END) AS Det2
                  , (CASE WHEN c.A3>c.A4 THEN 1 ELSE 0 END) AS Det3, (CASE WHEN c.A4>c.A5 THEN 1 ELSE 0 END) AS Det4
                  , (CASE WHEN c.A1<c.A2 THEN 1 ELSE 0 END) AS Imp1, (CASE WHEN c.A2<c.A3 THEN 1 ELSE 0 END) AS Imp2
                  , (CASE WHEN c.A3<c.A4 THEN 1 ELSE 0 END) AS Imp3) f
CROSS APPLY (SELECT CASE WHEN f.Det1=1 OR (f.Det2+f.Det3+f.Det4)>=2 THEN 'Red'
                         WHEN f.Imp1=1 AND f.Imp2=1 AND f.Imp3=1 THEN 'Green'
                         ELSE 'Amber' END AS Rating) rt;

SELECT  r.S, r.HeldGroup, r.Rating, COUNT(*) AS Cases
INTO    #fact_rag
FROM    #held_rating r
GROUP BY r.S, r.HeldGroup, r.Rating;

/* ===== Latest-month forecast (same pipeline as the notebook, stages 00-04) ===== */
/* ---------- 00_params ---------- */
/* 00_params: single date input -> derived parameters and the 48-month window.
   The only value passed in is the first day of the snapshot month (the SAS &monthend). */
SELECT  p.MonthStart
      , CAST(YEAR(p.MonthStart)*100+MONTH(p.MonthStart) AS VARCHAR(6)) AS Yyyymm
      , RIGHT(CAST(YEAR(p.MonthStart)*100+MONTH(p.MonthStart) AS VARCHAR(6)),4) AS Yymm
      , DATEADD(MONTH,-1,p.MonthStart) AS PrevMonthStart
      , 48 AS MaxMonths /* SAS &max - do not change */
INTO    #params
FROM    (SELECT (SELECT LatestMonth FROM #p) AS MonthStart) p;

WITH n AS (
    SELECT 0 AS MonthOffset
    UNION ALL
    SELECT n.MonthOffset+1 FROM n CROSS JOIN #params p WHERE n.MonthOffset+1<p.MaxMonths
)
SELECT  n.MonthOffset
      , CAST(YEAR(DATEADD(MONTH,-n.MonthOffset,p.MonthStart))*100+MONTH(DATEADD(MONTH,-n.MonthOffset,p.MonthStart)) AS VARCHAR(6)) AS Yyyymm
INTO    #months
FROM    n CROSS JOIN #params p;

/* ---------- 01_base ---------- */
/* 01_base: ONE pass over the fact table for all 48 months (replaces SAS core + m1..m7 + 48 x step-2 queries).
   Filters are identical to the SAS ones. One row per account per month. */
SELECT  mo.MonthOffset
      , CASE WHEN lu.Allocated_AccountNumber IS NOT NULL THEN lu.Allocated_AccountNumber ELSE da.AccountNumber END AS AccountNumber
      , da.AccountStartDate
      , da.AccountEndDate
      , dm.BatchDate
      , fma.CapitalBalanceLive
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') AND fma.StandardArrearsAmount>0 THEN fma.StandardArrearsAmount
             WHEN dc.CompanyName IN ('Skipton Building Society') AND fma.ContractualArrearsAmount>0 THEN fma.ContractualArrearsAmount
             ELSE 0 END AS ArrAmt
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') THEN fma.StandardArrearsInMonths
             WHEN dc.CompanyName IN ('Skipton Building Society') THEN fma.ContractualArrearsInMonths END AS MIARaw
      , CASE WHEN das.AccountStatus='Possession' THEN 1 ELSE 0 END AS Pos
      , CASE WHEN dpd.PK_Date IS NULL THEN 0 ELSE 1 END AS PossDateMatched
      , CASE WHEN dpd.CalendarYear*100+dpd.CalendarMonthNumber=dm.CalendarMonthYear THEN 1 ELSE 0 END AS RepLM
      , CASE WHEN YEAR(da.AccountEndDate)*100+MONTH(da.AccountEndDate)=dm.CalendarMonthYear THEN 1 ELSE 0 END AS RedLM
INTO    #fm
FROM    P_DW.dbo.factMortgageAccountMonthSS fma
INNER JOIN P_DW.dbo.dimAccount da         ON fma.FK_Account = da.PK_Account
INNER JOIN P_DW.dbo.dimCompany dc         ON fma.FK_Company = dc.PK_Company
INNER JOIN P_DW.dbo.dimAccountStates das  ON fma.FK_AccountStates = das.PK_AccountStates
INNER JOIN P_DW.dbo.dimProduct dp         ON fma.FK_CurrentMortgageProduct = dp.PK_Product
INNER JOIN P_DW.dbo.dimMonth dm           ON fma.FK_SnapshotDate = dm.PK_Month
INNER JOIN #months mo                     ON dm.CalendarMonthYear = mo.Yyyymm
LEFT JOIN  P_DW.dbo.dimDate dpd           ON fma.FK_PossessionDate = dpd.PK_Date
LEFT JOIN  P_ODS.reference.AHLNYMMigratedAccounts lu
       ON  da.AccountPool = lu.AHLNYM_PoolID AND da.AccountNumber = lu.AHLNYM_AccountNumber
WHERE   dc.CompanyName IN ('Skipton Building Society','Amber Homeloans Ltd','North Yorkshire Mortgages')
AND     da.AccountPool<>'DRC00001'
AND     da.AccountSubType='Primary'
AND     da.CurrentAccountClassification<>'Pure Commercial'
AND     da.AccountStartDate IS NOT NULL /*Removes Delayed Completions*/
AND     dp.ProductCode NOT IN ('MIN01','HOM10','HM120','HM121','HM122','HM123','HM124','HM125') /*SBS deed accounts + Holmesdale deed and fair value accounts*/
AND     (das.AccountStatus IN ('Live','Possession') OR
        (da.AccountEndDate IS NOT NULL AND YEAR(da.AccountEndDate)*100+MONTH(da.AccountEndDate)=dm.CalendarMonthYear)); /*Includes month end redemptions*/

/* Month-level flags derived once (Y/N columns of SAS step 2 become 1/0) */
SELECT  f.MonthOffset, f.AccountNumber, f.Pos, f.ArrAmt
      , CASE WHEN f.CapitalBalanceLive<=0 THEN 0 ELSE f.CapitalBalanceLive END AS Bal
      , CASE WHEN f.MIARaw>=1 THEN 1 ELSE 0 END AS M1P
      , CASE WHEN f.MIARaw>=3 THEN 1 ELSE 0 END AS M3P
      , CASE WHEN f.MIARaw>=6 THEN 1 ELSE 0 END AS M6P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=0.8333 THEN 1 ELSE 0 END AS R1P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=2.4999 THEN 1 ELSE 0 END AS R3P
      , CASE WHEN f.CapitalBalanceLive>0 AND f.ArrAmt>0 AND ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6)>=4.9998 THEN 1 ELSE 0 END AS R6P
INTO    #hist
FROM    #fm f;

/* ---------- 02_core ---------- */
/* 02_core: SAS steps 1, 3, 4 (flags) and 5 (rating / expected arrears) at account level.
   SAS built 48 x 6 Y/N columns, concatenated them into 48-character strings and used INDEX()/SUBSTR().
   Equivalent here without strings:
     Dur     = length of the unbroken run of Y starting at the snapshot month        (= INDEX(string,'N')-1, or 48)
     DurPrev = length of the unbroken run of Y starting one month earlier             (= SUBSTR(string,2,k)='Y..Y' test for k <= DurPrev)
   A month where the account is absent counts as 'N', exactly as the SAS merge left it blank -> 'N'. */

/* Rows where the flag is Y, numbered in month order; the run is unbroken while MonthOffset = row number - 1 */
SELECT  y.AccountNumber, y.Series, y.MonthOffset
      , ROW_NUMBER() OVER (PARTITION BY y.AccountNumber, y.Series ORDER BY y.MonthOffset) AS rn
      , ROW_NUMBER() OVER (PARTITION BY y.AccountNumber, y.Series, CASE WHEN y.MonthOffset>=1 THEN 1 ELSE 0 END ORDER BY y.MonthOffset) AS rn1
INTO    #yrows
FROM   (SELECT h.AccountNumber, h.MonthOffset, s.Series
        FROM   #hist h
        CROSS APPLY (VALUES ('M1P',h.M1P),('M3P',h.M3P),('M6P',h.M6P),('R1P',h.R1P),('R3P',h.R3P),('R6P',h.R6P)) s(Series,Flag)
        WHERE  s.Flag=1) y;

SELECT  r.AccountNumber
      , COUNT(CASE WHEN r.Series='M1P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS M1PDur
      , COUNT(CASE WHEN r.Series='M3P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS M3PDur
      , COUNT(CASE WHEN r.Series='M6P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS M6PDur
      , COUNT(CASE WHEN r.Series='R1P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS R1PDur
      , COUNT(CASE WHEN r.Series='R3P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS R3PDur
      , COUNT(CASE WHEN r.Series='R6P' AND r.MonthOffset=r.rn-1 THEN 1 END) AS R6PDur
      , COUNT(CASE WHEN r.Series='M1P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS M1PDurPrev
      , COUNT(CASE WHEN r.Series='M3P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS M3PDurPrev
      , COUNT(CASE WHEN r.Series='M6P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS M6PDurPrev
      , COUNT(CASE WHEN r.Series='R1P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS R1PDurPrev
      , COUNT(CASE WHEN r.Series='R3P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS R3PDurPrev
      , COUNT(CASE WHEN r.Series='R6P' AND r.MonthOffset>=1 AND r.MonthOffset=r.rn1 THEN 1 END) AS R6PDurPrev
INTO    #dur
FROM    #yrows r
GROUP BY r.AccountNumber;

/* Last 7 months' balance / arrears (SAS m1..m7) and prior-month possession flag (Pos2) */
SELECT  h.AccountNumber
      , MAX(CASE WHEN h.MonthOffset=0 THEN h.Bal END) AS Bal1, MAX(CASE WHEN h.MonthOffset=0 THEN h.ArrAmt END) AS Arr1
      , MAX(CASE WHEN h.MonthOffset=1 THEN h.Bal END) AS Bal2, MAX(CASE WHEN h.MonthOffset=1 THEN h.ArrAmt END) AS Arr2
      , MAX(CASE WHEN h.MonthOffset=2 THEN h.Bal END) AS Bal3, MAX(CASE WHEN h.MonthOffset=2 THEN h.ArrAmt END) AS Arr3
      , MAX(CASE WHEN h.MonthOffset=3 THEN h.Bal END) AS Bal4, MAX(CASE WHEN h.MonthOffset=3 THEN h.ArrAmt END) AS Arr4
      , MAX(CASE WHEN h.MonthOffset=4 THEN h.Bal END) AS Bal5, MAX(CASE WHEN h.MonthOffset=4 THEN h.ArrAmt END) AS Arr5
      , MAX(CASE WHEN h.MonthOffset=5 THEN h.Bal END) AS Bal6, MAX(CASE WHEN h.MonthOffset=5 THEN h.ArrAmt END) AS Arr6
      , MAX(CASE WHEN h.MonthOffset=6 THEN h.Bal END) AS Bal7, MAX(CASE WHEN h.MonthOffset=6 THEN h.ArrAmt END) AS Arr7
      , MAX(CASE WHEN h.MonthOffset=1 THEN h.Pos END) AS Pos2
INTO    #last7
FROM    #hist h
WHERE   h.MonthOffset<=6
GROUP BY h.AccountNumber;

/* Core: snapshot-month accounts + their history (SAS step 1 core, merged with perf and step 3 durations) */
SELECT  f.AccountNumber
      , CONVERT(DATE,f.AccountStartDate) AS CompDate
      , x.AgeDays
      , x.AgeYears
      , CASE WHEN x.AgeYears>=3 AND f.CapitalBalanceLive>0 THEN 1 ELSE 0 END AS Mature
      , CASE WHEN x.AgeYears>=3 AND f.CapitalBalanceLive>0 THEN f.CapitalBalanceLive ELSE 0 END AS MatureBal
      , CASE WHEN f.ArrAmt>0 AND f.CapitalBalanceLive>0 THEN ROUND((f.ArrAmt/f.CapitalBalanceLive)*100,6) ELSE 0 END AS ATBR
      , CASE WHEN f.MIARaw>0 THEN ROUND(f.MIARaw,3) ELSE 0 END AS MIA
      , f.Pos AS Repossessed
      , f.RepLM
      , f.RedLM
      , l.Bal1, l.Arr1, l.Bal2, l.Arr2, l.Bal3, l.Arr3, l.Bal4, l.Arr4, l.Bal5, l.Arr5, l.Bal6, l.Arr6, l.Bal7, l.Arr7
      , l.Pos2
      , COALESCE(d.M1PDur,0) AS M1PDur, COALESCE(d.M3PDur,0) AS M3PDur, COALESCE(d.M6PDur,0) AS M6PDur
      , COALESCE(d.R1PDur,0) AS R1PDur, COALESCE(d.R3PDur,0) AS R3PDur, COALESCE(d.R6PDur,0) AS R6PDur
      , COALESCE(d.M1PDurPrev,0) AS M1PDurPrev, COALESCE(d.M3PDurPrev,0) AS M3PDurPrev, COALESCE(d.M6PDurPrev,0) AS M6PDurPrev
      , COALESCE(d.R1PDurPrev,0) AS R1PDurPrev, COALESCE(d.R3PDurPrev,0) AS R3PDurPrev, COALESCE(d.R6PDurPrev,0) AS R6PDurPrev
INTO    #core_a
FROM    #fm f
CROSS APPLY (SELECT CASE WHEN f.AccountStartDate IS NULL OR f.AccountStartDate>f.BatchDate THEN 0 ELSE DATEDIFF(DAY,f.AccountStartDate,f.BatchDate) END AS AgeDays
                   , CASE WHEN f.AccountStartDate IS NULL OR f.AccountStartDate>f.BatchDate THEN 0
                          ELSE ROUND(CONVERT(FLOAT,(DATEDIFF(DAY,f.AccountStartDate,f.BatchDate)))/365,2) END AS AgeYears) x
LEFT JOIN #last7 l ON l.AccountNumber=f.AccountNumber
LEFT JOIN #dur   d ON d.AccountNumber=f.AccountNumber
WHERE   f.MonthOffset=0;

/* ---------- 02b_core_flags ---------- */
/* 02b: SAS step 4 account-level flags + step 5 (payment rating, average arrears reduction, expected arrears).
   SAS treats a missing number as smaller than any number in comparisons; arrears are never negative,
   so COALESCE(arrears,-1) reproduces that behaviour exactly. In MAX(0,x) a missing x counts as 0. */
SELECT  a.*
      , CASE WHEN a.M6PDur=12 AND a.Repossessed=0 THEN 1 ELSE 0 END AS MLTAIn
      , CASE WHEN a.M6PDur>12 AND a.M6PDur<=24 AND a.Repossessed=0 THEN 1 ELSE 0 END AS MLTAHeld1
      , CASE WHEN a.M6PDur>24 AND a.M6PDur<=36 AND a.Repossessed=0 THEN 1 ELSE 0 END AS MLTAHeld2
      , CASE WHEN a.M6PDur>36 AND a.Repossessed=0 THEN 1 ELSE 0 END AS MLTAHeld3
      , CASE WHEN a.M6PDurPrev>=12 AND ((a.M6PDur=0 AND a.Pos2=0) OR a.RepLM=1) THEN 1 ELSE 0 END AS MLTAOut
      , CASE WHEN a.M6PDur=11 AND a.Repossessed=0 THEN 1 ELSE 0 END AS NextIn_1M
      , CASE WHEN a.M6PDur=10 AND a.Repossessed=0 THEN 1 ELSE 0 END AS NextIn_2M
      , CASE WHEN a.M6PDur=9  AND a.Repossessed=0 THEN 1 ELSE 0 END AS NextIn_3M
      , rt.Rating
      , rt.AvArrRed
      , CASE WHEN rt.Rating='Green' OR (rt.Rating='Amber' AND rt.AvArrRed>0) THEN a.Arr1-(rt.AvArrRed*1) ELSE a.Arr1 END AS ExpAB1
      , CASE WHEN rt.Rating='Green' OR (rt.Rating='Amber' AND rt.AvArrRed>0) THEN a.Arr1-(rt.AvArrRed*2) ELSE a.Arr1 END AS ExpAB2
      , CASE WHEN rt.Rating='Green' OR (rt.Rating='Amber' AND rt.AvArrRed>0) THEN a.Arr1-(rt.AvArrRed*3) ELSE a.Arr1 END AS ExpAB3
INTO    #core
FROM    #core_a a
CROSS APPLY (SELECT COALESCE(a.Arr1,-1) AS A1, COALESCE(a.Arr2,-1) AS A2, COALESCE(a.Arr3,-1) AS A3
                  , COALESCE(a.Arr4,-1) AS A4, COALESCE(a.Arr5,-1) AS A5, COALESCE(a.Arr6,-1) AS A6, COALESCE(a.Arr7,-1) AS A7) c
CROSS APPLY (SELECT (CASE WHEN c.A1>c.A2 THEN 1 ELSE 0 END) AS Det1, (CASE WHEN c.A2>c.A3 THEN 1 ELSE 0 END) AS Det2
                  , (CASE WHEN c.A3>c.A4 THEN 1 ELSE 0 END) AS Det3, (CASE WHEN c.A4>c.A5 THEN 1 ELSE 0 END) AS Det4
                  , (CASE WHEN c.A1<c.A2 THEN 1 ELSE 0 END) AS Imp1, (CASE WHEN c.A2<c.A3 THEN 1 ELSE 0 END) AS Imp2
                  , (CASE WHEN c.A3<c.A4 THEN 1 ELSE 0 END) AS Imp3) f
CROSS APPLY (SELECT CASE WHEN a.Arr2 IS NOT NULL AND a.Arr2>a.Arr1 THEN a.Arr2-a.Arr1 ELSE 0 END AS Red1
                  , CASE WHEN a.Arr3 IS NOT NULL AND a.Arr2 IS NOT NULL AND a.Arr3>a.Arr2 THEN a.Arr3-a.Arr2 ELSE 0 END AS Red2
                  , CASE WHEN a.Arr4 IS NOT NULL AND a.Arr3 IS NOT NULL AND a.Arr4>a.Arr3 THEN a.Arr4-a.Arr3 ELSE 0 END AS Red3) rd
CROSS APPLY (SELECT CASE WHEN f.Det1=1 OR (f.Det2+f.Det3+f.Det4)>=2 THEN 'Red'
                         WHEN f.Imp1=1 AND f.Imp2=1 AND f.Imp3=1 THEN 'Green'
                         ELSE 'Amber' END AS Rating
                  /* median of three, then ROUND(...,1) in SAS = nearest whole pound */
                  , ROUND(CASE WHEN (rd.Red1>=rd.Red2 AND rd.Red1<=rd.Red3) OR (rd.Red1<=rd.Red2 AND rd.Red1>=rd.Red3) THEN rd.Red1
                               WHEN (rd.Red2>=rd.Red1 AND rd.Red2<=rd.Red3) OR (rd.Red2<=rd.Red1 AND rd.Red2>=rd.Red3) THEN rd.Red2
                               ELSE rd.Red3 END,0) AS AvArrRed) rt;

/* ---------- 03_lookups ---------- */
/* 03_lookups: snapshot-month lookups (SAS step 6: accounts, CMS, Dec, redsta). Logic unchanged. */

/*Account Data*/
SELECT  CASE WHEN lu.Allocated_AccountNumber IS NOT NULL THEN lu.Allocated_AccountNumber ELSE da.AccountNumber END AS AccountNumber
      , CASE WHEN dc.CompanyName='Amber Homeloans Ltd' OR da.AccountOrigin='Amber Homeloans Ltd' THEN 'AHL'
             WHEN dc.CompanyName='North Yorkshire Mortgages' OR da.AccountOrigin='North Yorkshire Mortgages Ltd' THEN 'NYM'
             ELSE 'SBS' END AS Lender
      , da.AccountNumber AS AccountOriginal
      , da.CurrentAccountClassification
      , dsp.SubPopulationCode
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') AND fma.StandardArrearsInMonths>0 THEN fma.StandardArrearsInMonths
             WHEN dc.CompanyName IN ('Skipton Building Society') AND fma.ContractualArrearsInMonths>0 THEN fma.ContractualArrearsInMonths
             ELSE 0 END AS Contractual_MIA
      , CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') AND fma.StandardArrearsAmount>0 THEN fma.StandardArrearsAmount
             WHEN dc.CompanyName IN ('Skipton Building Society') AND fma.ContractualArrearsAmount>0 THEN fma.ContractualArrearsAmount
             ELSE 0 END AS Contractual_Arrears
      , fma.HalifaxValuation AS HPI_Val
      , ROUND(fma.[HPI LTV],1) AS LTV
      , CASE WHEN drt.RepaymentTypeGroup='Capital & Interest' THEN 'C&I' WHEN drt.RepaymentTypeGroup='Part & Part' THEN 'P&P' ELSE 'I/O' END AS Rep_Type
      , dms.ONSRegionCode AS HPI_Region
      , YEAR(da.AccountStartDate) AS CompletionYear
      , CASE WHEN darr.ArrangementTypeCode<1 THEN 'N' ELSE 'Y' END AS ArrangementLive
      , CASE WHEN da.AccountEndDate IS NULL AND a97.dc_ins_o_dt IS NOT NULL
              AND (a97.dc_wdrwn_o_dt IS NULL OR a97.dc_wdrwn_o_dt < a97.dc_ins_o_dt)
              AND (a97.dc_poses_o_dt IS NULL OR a97.dc_poses_o_dt < a97.dc_ins_o_dt) THEN 'Y' ELSE 'N' END AS Litigation
      , CONVERT(DATE, a97.dc_evict_o_dt) AS EvictionDate
      , CONVERT(DATE, a97.dc_poses_o_dt) AS PossessionDate
      , CONVERT(DATE, a97.dc_wdrwn_o_dt) AS ProceedingsWithdrawnDate
      , CASE WHEN da.AccountEndDate IS NOT NULL AND da.AccountEndDate<dm.ReportingMonth THEN 1 ELSE 0 END AS RedeemedFlag
      , CASE WHEN das.AccountStatus='Possession' THEN 'Y' ELSE 'N' END AS Repossessed_Ind
INTO    #accounts
FROM    P_DW.dbo.factMortgageAccountMonthSS fma
INNER JOIN P_DW.dbo.dimAccount da            ON fma.FK_Account = da.PK_Account
INNER JOIN P_DW.dbo.dimCompany dc            ON fma.FK_Company = dc.PK_Company
INNER JOIN P_DW.dbo.dimRepaymentType drt     ON fma.FK_RepaymentType = drt.PK_RepaymentType
INNER JOIN P_DW.dbo.dimMortgageSecurity dms  ON fma.FK_MortgageSecurity = dms.PK_MortgageSecurity
INNER JOIN P_DW.dbo.dimProduct dp            ON fma.FK_CurrentMortgageProduct = dp.PK_Product
INNER JOIN P_DW.dbo.dimMonth dm              ON fma.FK_SnapshotDate = dm.PK_Month
INNER JOIN P_DW.dbo.dimAccountStates das     ON fma.FK_AccountStates = das.PK_AccountStates
INNER JOIN P_DW.dbo.dimSubPopulation dsp     ON fma.FK_SubPopulation = dsp.PK_SubPopulation
INNER JOIN P_DW.dbo.dimArrangement darr      ON fma.FK_ArrangementType = darr.PK_ArrangementType
LEFT JOIN  P_ODS.reference.AHLNYMMigratedAccounts lu
       ON  da.AccountPool = lu.AHLNYM_PoolID AND da.AccountNumber = lu.AHLNYM_AccountNumber
LEFT JOIN (SELECT b.* FROM (SELECT a.*, RANK() OVER(PARTITION BY a.accnbr_o ORDER BY a.oid DESC, a._timestamp DESC) AS LatestRecord
                            FROM P_ODS.SKIPCORE.ARR97 a WHERE a.pool_id_o='SBS00001') b
           WHERE b.LatestRecord=1) a97
       ON  da.AccountNumber = a97.accnbr_o
WHERE   dc.CompanyName IN ('Skipton Building Society','Amber Homeloans Ltd','North Yorkshire Mortgages')
AND     da.AccountPool<>'DRC00001'
AND     dm.CalendarMonthYear=(SELECT Yyyymm FROM #params)
AND     da.AccountSubType='Primary'
AND     da.CurrentAccountClassification<>'Pure Commercial'
AND     da.AccountStartDate IS NOT NULL /*Removes Delayed Completions*/
AND     dp.ProductCode NOT IN ('MIN01','HOM10','HM120','HM121','HM122','HM123','HM124','HM125')
AND     (das.AccountStatus IN ('Live','Possession') OR
        (da.AccountEndDate IS NOT NULL AND YEAR(da.AccountEndDate)*100+MONTH(da.AccountEndDate)=dm.CalendarMonthYear)); /*Includes month end redemptions*/

/*Account CMS*/
SELECT  CASE WHEN lu.Allocated_PrimaryAccount IS NOT NULL THEN lu.Allocated_PrimaryAccount ELSE dpa.AccountNumber END AS AccountNumber
      , SUM(fma.AccountCMSCurrent) AS CMS_Current
      , SUM(fma.AccountCMSNextMonth) AS CMS_Next
INTO    #cms
FROM    P_DW.dbo.factMortgageAccountMonthSS fma
INNER JOIN P_DW.dbo.dimAccount da        ON fma.FK_Account = da.PK_Account
INNER JOIN P_DW.dbo.dimAccount dpa       ON fma.FK_PrimaryAccount = dpa.PK_Account
INNER JOIN P_DW.dbo.dimCompany dc        ON fma.FK_Company = dc.PK_Company
INNER JOIN P_DW.dbo.dimMonth dm          ON fma.FK_SnapshotDate = dm.PK_Month
INNER JOIN P_DW.dbo.dimAccountStates das ON fma.FK_AccountStates = das.PK_AccountStates
LEFT JOIN  P_ODS.reference.AHLNYMMigratedAccounts lu
       ON  da.AccountPool = lu.AHLNYM_PoolID AND da.AccountNumber = lu.AHLNYM_AccountNumber
WHERE   dc.CompanyName IN ('Skipton Building Society','Amber Homeloans Ltd','North Yorkshire Mortgages')
AND     da.AccountPool<>'DRC00001'
AND     dm.CalendarMonthYear=(SELECT Yyyymm FROM #params)
AND     das.AccountStatus IN ('Live','Possession')
AND     da.CurrentAccountClassification<>'Pure Commercial'
AND     da.AccountStartDate IS NOT NULL /*Removes Delayed Completions*/
GROUP BY CASE WHEN lu.Allocated_PrimaryAccount IS NOT NULL THEN lu.Allocated_PrimaryAccount ELSE dpa.AccountNumber END;

/*Deceased */
SELECT DISTINCT
        CASE WHEN lu.Allocated_AccountNumber IS NOT NULL THEN lu.Allocated_AccountNumber ELSE da.AccountNumber END AS AccountNumber
      , 1 AS Deceased
INTO    #dec
FROM    P_DW.dbo.factMortgageAccountMonthSS fma
INNER JOIN P_DW.dbo.dimAccount da             ON fma.FK_Account = da.PK_Account
INNER JOIN P_DW.dbo.dimCompany dc             ON fma.FK_Company = dc.PK_Company
INNER JOIN P_DW.dbo.dimMonth dm               ON fma.FK_SnapshotDate = dm.PK_Month
INNER JOIN P_DW.dbo.dimAccountStates das      ON fma.FK_AccountStates = das.PK_AccountStates
INNER JOIN P_DW.dbo.bridgeAccountCustomer bac ON da.PK_Account = bac.FK_Account
INNER JOIN P_DW.dbo.dimCustomer dcu           ON bac.FK_Customer = dcu.PK_Customer
INNER JOIN P_DW.dbo.dimMortgageSecurity dms   ON fma.FK_MortgageSecurity = dms.PK_MortgageSecurity
LEFT JOIN  P_ODS.reference.AHLNYMMigratedAccounts lu
       ON  da.AccountPool = lu.AHLNYM_PoolID AND da.AccountNumber = lu.AHLNYM_AccountNumber
WHERE   dc.CompanyName IN ('Skipton Building Society','Amber Homeloans Ltd','North Yorkshire Mortgages')
AND     da.AccountPool<>'DRC00001'
AND     dm.CalendarMonthYear=(SELECT Yyyymm FROM #params)
AND     da.AccountSubType='Primary'
AND     das.AccountStatus IN ('Live','Possession')
AND     da.CurrentAccountClassification<>'Pure Commercial'
AND     (CASE WHEN dc.CompanyName IN ('Amber Homeloans Ltd','North Yorkshire Mortgages') AND fma.StandardArrearsAmount>0 THEN fma.StandardArrearsAmount
              WHEN dc.CompanyName IN ('Skipton Building Society') AND fma.ContractualArrearsAmount>0 THEN fma.ContractualArrearsAmount
              ELSE 0 END)>0
AND     da.AccountStartDate IS NOT NULL /*Removes Delayed Completions*/
AND     (dcu.CustomerDateofDeath IS NOT NULL OR dms.PostalName LIKE ('%DECD%') OR dms.PostalName LIKE ('%PERS REPS%'));

/*Redemption statement requested in the snapshot month (SAS: previous calendar month relative to GETDATE())*/
SELECT  b.AccountNumber, b.Red_Letter_Sent, 1 AS RedStaInd
INTO    #redsta
FROM   (SELECT a.*, RANK() OVER(PARTITION BY a.AccountNumber ORDER BY a.Red_Letter_Sent DESC, a.oid DESC) AS LastSent
        FROM  (SELECT a98.accnbr_o AS AccountNumber, a98.lettcode_o AS Letter_Code
                    , CONVERT(DATE,a98.dc_creat_o_dt) AS Red_Letter_Sent, a98.oid
               FROM   P_ODS.SKIPCORE.ADM98 a98
               WHERE  a98.pool_id_o='SBS00001'
               AND    a98.lettcode_o IN ('RED001','RED01F','RED01E')
               AND    a98.dc_creat_o_dt BETWEEN (SELECT MonthStart FROM #params) AND EOMONTH((SELECT MonthStart FROM #params))) a) b
WHERE   b.LastSent=1;

/* ---------- 04_outputs ---------- */
/* 04_outputs: SAS steps 4 (summary), 5 (RAG summary), 6 and 7 (account-level lists + merges).
   One enriched table is built once (core + accounts + CMS + deceased + redemption statement); every list is a selection from it. */

SELECT  c.*
      , CASE WHEN c.MLTAHeld1=1 THEN 'LT12M' WHEN c.MLTAHeld2=1 THEN '12_23M' WHEN c.MLTAHeld3=1 THEN '24M_Plus' END AS HeldGroup
      , CASE WHEN c.M6PDur-12>0 THEN c.M6PDur-12 ELSE 0 END AS LTADur
      , a.Lender, a.AccountOriginal, a.CurrentAccountClassification, a.SubPopulationCode, a.Contractual_MIA, a.Contractual_Arrears
      , a.HPI_Val, a.LTV, a.Rep_Type, a.HPI_Region, a.CompletionYear, a.ArrangementLive, a.Litigation
      , a.EvictionDate, a.PossessionDate, a.ProceedingsWithdrawnDate, a.RedeemedFlag, a.Repossessed_Ind
      , m.CMS_Current, m.CMS_Next
      , d.Deceased
      , r.Red_Letter_Sent, r.RedStaInd
      , DATEDIFF(MONTH,(SELECT MonthStart FROM #params),a.EvictionDate) AS EvMonthIdx
      , ROUND(CAST(c.ExpAB1 AS FLOAT)/NULLIF(CAST(m.CMS_Next AS FLOAT),0),5) AS ExpMIA1
      , ROUND(CAST(c.ExpAB2 AS FLOAT)/NULLIF(CAST(m.CMS_Next AS FLOAT),0),5) AS ExpMIA2
      , ROUND(CAST(c.ExpAB3 AS FLOAT)/NULLIF(CAST(m.CMS_Next AS FLOAT),0),5) AS ExpMIA3
INTO    #enriched
FROM    #core c
LEFT JOIN #accounts a ON a.AccountNumber=c.AccountNumber
LEFT JOIN #cms m      ON m.AccountNumber=c.AccountNumber
LEFT JOIN #dec d      ON d.AccountNumber=c.AccountNumber
LEFT JOIN #redsta r   ON r.AccountNumber=c.AccountNumber;

/* ---- Summary (SAS proc summary, long form: one row per metric; the notebook pivots it to the SAS column layout) ---- */
CREATE TABLE #summary_long (Metric VARCHAR(40) NOT NULL, Value DECIMAL(24,4) NULL);

INSERT INTO #summary_long (Metric, Value)
SELECT  CONCAT(v.Series, CAST(k.K AS VARCHAR(2)), x.Kind), SUM(x.Val)
FROM    #core c
CROSS APPLY (VALUES ('M1P',c.M1PDur,c.M1PDurPrev),('M3P',c.M3PDur,c.M3PDurPrev),('M6P',c.M6PDur,c.M6PDurPrev)
                  , ('R1P',c.R1PDur,c.R1PDurPrev),('R3P',c.R3PDur,c.R3PDurPrev),('R6P',c.R6PDur,c.R6PDurPrev)) v(Series,Dur,DurPrev)
CROSS JOIN (VALUES (3),(6),(12),(24)) k(K)
CROSS APPLY (VALUES ('In',   CASE WHEN v.Dur=k.K AND c.Repossessed=0 THEN 1 END)
                  , ('Held', CASE WHEN v.Dur>k.K AND c.Repossessed=0 THEN 1 END)
                  , ('Out',  CASE WHEN v.DurPrev>=k.K AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN -1 END)) x(Kind,Val)
GROUP BY v.Series, k.K, x.Kind;

INSERT INTO #summary_long (Metric, Value)
SELECT  z.Metric, SUM(z.Val)
FROM    #core c
CROSS APPLY (VALUES ('M',c.M6PDur,c.M6PDurPrev),('R',c.R6PDur,c.R6PDurPrev)) v(P,Dur,DurPrev)
CROSS APPLY (VALUES ('LTAIn',    CASE WHEN v.Dur=12 AND c.Repossessed=0 THEN 1 END,                CASE WHEN v.Dur=12 AND c.Repossessed=0 THEN c.Bal1 END)
                  , ('LTAHeld1', CASE WHEN v.Dur>12 AND v.Dur<=24 AND c.Repossessed=0 THEN 1 END,  CASE WHEN v.Dur>12 AND v.Dur<=24 AND c.Repossessed=0 THEN c.Bal1 END)
                  , ('LTAHeld2', CASE WHEN v.Dur>24 AND v.Dur<=36 AND c.Repossessed=0 THEN 1 END,  CASE WHEN v.Dur>24 AND v.Dur<=36 AND c.Repossessed=0 THEN c.Bal1 END)
                  , ('LTAHeld3', CASE WHEN v.Dur>36 AND c.Repossessed=0 THEN 1 END,                CASE WHEN v.Dur>36 AND c.Repossessed=0 THEN c.Bal1 END)
                  , ('LTAOut',   CASE WHEN v.DurPrev>=12 AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN -1 END
                               , CASE WHEN v.DurPrev>=12 AND ((v.Dur=0 AND c.Pos2=0) OR c.RepLM=1) THEN c.Bal2 END)) n(Nm,Cnt,Bal)
CROSS APPLY (VALUES (CONCAT(v.P,n.Nm), n.Cnt),(CONCAT(v.P,n.Nm,'_Bal'), n.Bal)) z(Metric,Val)
GROUP BY z.Metric;

INSERT INTO #summary_long (Metric, Value)
SELECT  t.Metric, t.Value
FROM   (SELECT 'Mature' AS Metric, SUM(Mature) AS Value FROM #core
        UNION ALL SELECT 'MatureBal', SUM(MatureBal) FROM #core
        UNION ALL SELECT 'NextIn_1M', SUM(CASE WHEN NextIn_1M=1 THEN 1 END) FROM #core
        UNION ALL SELECT 'NextIn_2M', SUM(CASE WHEN NextIn_2M=1 THEN 1 END) FROM #core
        UNION ALL SELECT 'NextIn_3M', SUM(CASE WHEN NextIn_3M=1 THEN 1 END) FROM #core
        UNION ALL SELECT '_FREQ_', COUNT(*) FROM #core) t;

/* ---- RAG rating of held LTA cases (SAS rag_rating_lta) ---- */
SELECT  e.HeldGroup
      , COUNT(*) AS _FREQ_
      , SUM(CASE WHEN e.Rating='Red'   THEN 1 END) AS Red
      , SUM(CASE WHEN e.Rating='Amber' THEN 1 END) AS Amber
      , SUM(CASE WHEN e.Rating='Green' THEN 1 END) AS Green
INTO    #rag
FROM    #enriched e
WHERE   e.MLTAHeld1+e.MLTAHeld2+e.MLTAHeld3>0
GROUP BY e.HeldGroup;

/* ---- LTA_In / LTA_Out / Held (SAS: in, out, held) in ONE table, split by ListName when exported ---- */
SELECT  x.ListName
      , e.AccountNumber, e.AgeYears, e.MIA, e.Bal1, e.Arr1, e.Rating, e.HeldGroup, e.LTADur
      , e.Lender, e.AccountOriginal, e.CurrentAccountClassification, e.SubPopulationCode, e.Contractual_MIA, e.Contractual_Arrears
      , e.HPI_Val, e.LTV, e.Rep_Type, e.HPI_Region, e.CompletionYear, e.ArrangementLive, e.Litigation
      , e.EvictionDate, e.PossessionDate, e.ProceedingsWithdrawnDate, e.RedeemedFlag, e.Repossessed_Ind
      , e.Deceased, e.Red_Letter_Sent, e.RedStaInd
INTO    #lta_lists
FROM    #enriched e
CROSS APPLY (VALUES ('LTA_In',  e.MLTAIn)
                  , ('LTA_Out', e.MLTAOut)
                  , ('Held',    CASE WHEN e.MLTAHeld1=1 OR e.MLTAHeld2=1 OR e.MLTAHeld3=1 THEN 1 ELSE 0 END)) x(ListName,Flag)
WHERE   x.Flag=1;

/* ---- Next roll-in / roll-out forecasts (SAS NextRoll_In, NextRoll_Out + group logic). Group=0 rows are kept here and
        filtered at export, exactly like SAS (out.NextRoll_* keep them, the Excel sheets do not). ---- */
SELECT  e.AccountNumber, e.AgeYears, e.MIA, e.Bal1, e.Arr1, e.M6PDur, e.Rating, e.AvArrRed, e.ExpAB1, e.ExpAB2, e.ExpAB3
      , e.Lender, e.AccountOriginal, e.SubPopulationCode, e.Contractual_MIA, e.Contractual_Arrears
      , e.HPI_Val, e.LTV, e.Rep_Type, e.HPI_Region, e.CompletionYear, e.ArrangementLive, e.Litigation
      , e.EvictionDate, e.PossessionDate, e.ProceedingsWithdrawnDate, e.RedeemedFlag, e.Repossessed_Ind
      , e.CMS_Current, e.CMS_Next, e.ExpMIA1, e.ExpMIA2, e.ExpMIA3
      , ev.EvFlag, g.Group1, g.Group2, g.Group3
      , CASE WHEN g.Group1=1 THEN 1 WHEN g.Group2=1 THEN 2 WHEN g.Group3=1 THEN 3 ELSE 0 END AS [Group]
      , e.Deceased, e.Red_Letter_Sent, e.RedStaInd
INTO    #nextroll_in
FROM    #enriched e
CROSS APPLY (SELECT CASE WHEN e.EvictionDate IS NULL THEN 0 WHEN e.EvMonthIdx BETWEEN 0 AND 2 THEN e.EvMonthIdx+1 ELSE 0 END AS EvFlag) ev
CROSS APPLY (SELECT CASE WHEN e.NextIn_1M=1 AND e.ExpMIA1>=6 AND ev.EvFlag<>1 THEN 1 ELSE 0 END AS Group1
                  , CASE WHEN e.NextIn_2M=1 AND e.ExpMIA2>=6 AND ev.EvFlag<>2 THEN 1 ELSE 0 END AS Group2
                  , CASE WHEN e.NextIn_3M=1 AND e.ExpMIA3>=6 AND ev.EvFlag<>3 THEN 1 ELSE 0 END AS Group3) g
WHERE   e.NextIn_1M=1 OR e.NextIn_2M=1 OR e.NextIn_3M=1;

SELECT  e.AccountNumber, e.AgeYears, e.MIA, e.Bal1, e.Arr1, e.M6PDur, e.Rating, e.AvArrRed, e.ExpAB1, e.ExpAB2, e.ExpAB3
      , e.Lender, e.AccountOriginal, e.SubPopulationCode, e.Contractual_MIA, e.Contractual_Arrears
      , e.HPI_Val, e.LTV, e.Rep_Type, e.HPI_Region, e.CompletionYear, e.ArrangementLive, e.Litigation
      , e.EvictionDate, e.PossessionDate, e.ProceedingsWithdrawnDate, e.RedeemedFlag, e.Repossessed_Ind
      , e.CMS_Current, e.CMS_Next, e.ExpMIA1, e.ExpMIA2, e.ExpMIA3
      , ev.EvFlag, g.Group1, g.Group2, g.Group3
      , CASE WHEN g.Group1=1 THEN 1 WHEN g.Group2=1 THEN 2 WHEN g.Group3=1 THEN 3 ELSE 0 END AS [Group]
      , e.Deceased, e.Red_Letter_Sent, e.RedStaInd
INTO    #nextroll_out
FROM    #enriched e
CROSS APPLY (SELECT CASE WHEN e.EvictionDate IS NULL THEN 0 WHEN e.EvMonthIdx BETWEEN 1 AND 3 THEN e.EvMonthIdx ELSE 0 END AS EvFlag) ev
/* SAS: a missing ExpMIA counts as smaller than 6, hence the COALESCE */
CROSS APPLY (SELECT CASE WHEN (e.AvArrRed>0 AND e.Rating IN ('Green','Amber') AND COALESCE(e.ExpMIA1,-1E9)<6) OR ev.EvFlag=1 THEN 1 ELSE 0 END AS Group1
                  , CASE WHEN (e.AvArrRed>0 AND e.Rating IN ('Green','Amber') AND COALESCE(e.ExpMIA2,-1E9)<6) OR ev.EvFlag=2 THEN 1 ELSE 0 END AS Group2
                  , CASE WHEN (e.AvArrRed>0 AND e.Rating IN ('Green','Amber') AND COALESCE(e.ExpMIA3,-1E9)<6) OR ev.EvFlag=3 THEN 1 ELSE 0 END AS Group3) g
WHERE   e.MLTAIn=1 OR e.MLTAHeld1=1 OR e.MLTAHeld2=1 OR e.MLTAHeld3=1;

/* ---------- 3-month forecast: Held(t+1) = Held(t) + In + Out ---------- */
SELECT  SUM(c.MLTAIn+c.MLTAHeld1+c.MLTAHeld2+c.MLTAHeld3) AS HeldCases
      , SUM((c.MLTAIn+c.MLTAHeld1+c.MLTAHeld2+c.MLTAHeld3)*c.Bal1) AS HeldBal
INTO    #fc_base
FROM    #core c;

SELECT  g.G
      , (SELECT COUNT(*) FROM #nextroll_in i WHERE i.[Group]=g.G) AS InCases
      , (SELECT COALESCE(SUM(i.Bal1),0) FROM #nextroll_in i WHERE i.[Group]=g.G) AS InBal
      , -(SELECT COUNT(*) FROM #nextroll_out o WHERE o.[Group]=g.G) AS OutCases
      , -(SELECT COALESCE(SUM(o.Bal1),0) FROM #nextroll_out o WHERE o.[Group]=g.G) AS OutBal
INTO    #fc_g
FROM   (VALUES (1),(2),(3)) g(G);

/* ---------- RESULT: lta_facts ---------- */
SELECT  CAST('LTA' AS VARCHAR(12)) AS Section, m.MonthStart, CAST(NULL AS DATE) AS ForecastMonth
      , CAST(f.Basis AS VARCHAR(8)) AS Basis, CAST(NULL AS VARCHAR(8)) AS Definition, CAST(NULL AS INT) AS Months
      , CAST(f.Band AS VARCHAR(20)) AS Band, CAST(NULL AS VARCHAR(20)) AS HeldGroup, CAST(NULL AS VARCHAR(8)) AS Rating
      , CAST(NULL AS VARCHAR(8)) AS Measure, f.SortOrder, CAST(f.Cases AS DECIMAL(24,4)) AS Cases, CAST(f.Balance AS DECIMAL(24,4)) AS Balance
FROM    #fact_lta f INNER JOIN #hmonths m ON m.MonthOffset=f.S
UNION ALL
SELECT  'Movements', m.MonthStart, NULL
      , CAST(CASE LEFT(f.Series,1) WHEN 'M' THEN 'MIA' ELSE 'ATBR' END AS VARCHAR(8))
      , CAST(CASE SUBSTRING(f.Series,2,1) WHEN '1' THEN '1+' WHEN '3' THEN '3+' ELSE '6+' END AS VARCHAR(8)), f.Months
      , NULL, NULL, NULL, CAST(f.Measure AS VARCHAR(8)), NULL, CAST(f.Cases AS DECIMAL(24,4)), NULL
FROM    #fact_movements f INNER JOIN #hmonths m ON m.MonthOffset=f.S
UNION ALL
SELECT  'Book', m.MonthStart, NULL, NULL, NULL, NULL, NULL, NULL, NULL, 'Aged book', NULL
      , CAST(b.MatureAccounts AS DECIMAL(24,4)), CAST(b.MatureBalance AS DECIMAL(24,4))
FROM    #fact_book b INNER JOIN #hmonths m ON m.MonthOffset=b.S
UNION ALL
SELECT  'RAG', m.MonthStart, NULL, NULL, NULL, NULL, NULL
      , CAST(CASE r.HeldGroup WHEN 'LT12M' THEN 'Held up to 12m' WHEN '12_23M' THEN 'Held 13-24m' ELSE 'Held 25m+' END AS VARCHAR(20))
      , CAST(r.Rating AS VARCHAR(8)), NULL, CASE r.HeldGroup WHEN 'LT12M' THEN 1 WHEN '12_23M' THEN 2 ELSE 3 END, CAST(r.Cases AS DECIMAL(24,4)), NULL
FROM    #fact_rag r INNER JOIN #hmonths m ON m.MonthOffset=r.S
UNION ALL
SELECT  'Forecast', fc.SnapshotMonth, fc.ForecastMonth, NULL, NULL, NULL, NULL, NULL, NULL
      , CAST(fc.Measure AS VARCHAR(8)), NULL, CAST(fc.Cases AS DECIMAL(24,4)), CAST(fc.Balance AS DECIMAL(24,4))
FROM   (
        SELECT  p.MonthStart AS SnapshotMonth
              , DATEADD(MONTH,t.G,p.MonthStart) AS ForecastMonth
              , v.Measure, v.Cases, v.Balance
        FROM   (SELECT g.G, g.InCases, g.InBal, g.OutCases, g.OutBal
                     , b.HeldCases + COALESCE(SUM(g.InCases+g.OutCases) OVER (ORDER BY g.G ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING),0) AS HeldCases
                     , b.HeldBal   + COALESCE(SUM(g.InBal+g.OutBal)     OVER (ORDER BY g.G ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING),0) AS HeldBal
                FROM #fc_g g CROSS JOIN #fc_base b) t
        CROSS JOIN #params p
        CROSS APPLY (VALUES ('Held',t.HeldCases,t.HeldBal),('In',t.InCases,t.InBal),('Out',t.OutCases,t.OutBal)) v(Measure,Cases,Balance)) fc;
