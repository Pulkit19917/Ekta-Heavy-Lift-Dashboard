/* =====================================================================
   LOGSHEET ANALYSIS - COMPLETE SCRIPT (PERFORMANCE-SAFE VERSION)
   Database : logsheet_analysis
   Table    : dbo.raw_fetched   (loaded from the Fetched sheet by load_fetched.py)

   RUN ORDER AFTER EVERY FRESH DATA LOAD
   PERFORMANCE NOTES: Adds a supporting index, avoids unnecessary Total HMR writes,
   and calculates Total HMR after opening-HMR fill steps and prevents zero/missing/negative readings from producing invalid totals.

   CHANGE IN THIS VERSION (HMR at Diesel Fill)
   - Total HMR is still calculated and shown exactly as before.
   - The AVERAGE (Avg Diesel LPH) no longer uses Total HMR. It now uses
         Avg Diesel LPH = Diesel issued / Total HMR at diesel
     where the HMR at diesel of one fill is
         current [hmr_at_diesel_fill] - previous recorded [hmr_at_diesel_fill]
     of the same machine (blank readings are skipped, so "the previous one
     that was recorded" is used).
   - New helper view dbo.vw_hmr_fill_runs (Part 4.0B) shows this row by row.
   - Two new columns are added at the END of dbo.vw_monthly_summary:
     [Total HMR at Diesel] and [Diesel Used for Avg]. Existing columns keep
     their names and order, so the dashboard keeps working.
   -------------------------------------------------------------------
   PART 1  DATA PREPARATION   (changes the table - run every time)
           1.1  Add [Total HMR] column if missing
           1.2  Fill missing opening HMR from the previous reading
           1.3  Calculate Total HMR

   PART 2  DATA QUALITY CHECK (read-only)
           2.1  Count of missing / invalid values

   PART 3  CHECKS AND REPORTS (read-only, run any of them when needed)
           3.1  Raw data, all columns
           3.2  Raw data, analysis columns only
           3.3  Monthly diesel analysis per machine
           3.4  Machines where the diesel average is NULL / zero HMR
           3.5  Monthly breakdown per machine (from start/end times)

   PART 4  DASHBOARD VIEW     (saves the final summary for the dashboard)
           4.0  Create the UID -> PO mapping table (once)
           4.0B Create dbo.vw_hmr_fill_runs  (HMR at diesel fill - run per fill) (NEW)
           4.1  Create / update dbo.vw_monthly_summary (includes the Doc column)
           4.2  Check the view
           4.2B HMR at diesel fill - row by row audit (NEW)
           4.3  Check the PO mapping

   After PART 4 runs, click "Reload from SQL" on the dashboard.
   ===================================================================== */

USE logsheet_analysis;
GO

SET NOCOUNT ON;
GO


/* #####################################################################
   PART 1 - DATA PREPARATION
   ##################################################################### */

/* ---------------------------------------------------------------------
   1.1  ENSURE THE [Total HMR] COLUMN EXISTS
   --------------------------------------------------------------------- */
IF COL_LENGTH('dbo.raw_fetched', 'Total HMR') IS NULL
BEGIN
    ALTER TABLE dbo.raw_fetched
    ADD [Total HMR] DECIMAL(18,2) NULL;
END;
GO

/* ---------------------------------------------------------------------
   PERFORMANCE INDEXES
   These indexes do not change any data or calculation rules. They help SQL
   Server locate earlier rows for the same UID and support PO/limit lookups.
   They are created only if an equivalent named index is not already present.
   --------------------------------------------------------------------- */
IF NOT EXISTS
(
    SELECT 1 FROM sys.indexes
    WHERE object_id = OBJECT_ID('dbo.raw_fetched')
      AND name = 'IX_raw_fetched_uid_source_row'
)
BEGIN
    CREATE NONCLUSTERED INDEX IX_raw_fetched_uid_source_row
        ON dbo.raw_fetched (uid, source_row)
        INCLUDE ([date], starting_hmr, closing_hmr);
END;
GO


/* ---------------------------------------------------------------------
   1.2  FILL MISSING OPENING (STARTING) HMR
   Rule : for a blank opening HMR, find the nearest EARLIER reading of
          the same UID. Prefer that row's Closing HMR; if it has none,
          use its Opening HMR.
   Order: session date, then source_row.
   Safe : only blank openings are filled; existing values are not changed.
   --------------------------------------------------------------------- */
;WITH MissingOpenings AS
(
    SELECT
        t.source_row,
        t.uid,
        CASE WHEN t.[date] LIKE '%/%' THEN TRY_CONVERT(date, t.[date], 103) ELSE TRY_CONVERT(date, t.[date], 23) END AS SessionDate
    FROM dbo.raw_fetched AS t
    WHERE NULLIF(LTRIM(RTRIM(t.starting_hmr)), '') IS NULL
      AND NULLIF(LTRIM(RTRIM(t.uid)), '') IS NOT NULL
      AND (CASE WHEN t.[date] LIKE '%/%' THEN TRY_CONVERT(date, t.[date], 103) ELSE TRY_CONVERT(date, t.[date], 23) END) IS NOT NULL
)
UPDATE target
SET target.starting_hmr =
    CONVERT(VARCHAR(50), previous_reading.PreviousHMR)
FROM dbo.raw_fetched AS target
INNER JOIN MissingOpenings AS m
    ON target.source_row = m.source_row
OUTER APPLY
(
    SELECT TOP (1)
        COALESCE
        (
            TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(p.closing_hmr)),  '')),
            TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(p.starting_hmr)), ''))
        ) AS PreviousHMR
    FROM dbo.raw_fetched AS p
    WHERE p.uid = m.uid
      AND
      (
          (CASE WHEN p.[date] LIKE '%/%' THEN TRY_CONVERT(date, p.[date], 103) ELSE TRY_CONVERT(date, p.[date], 23) END) < m.SessionDate
          OR
          (
              (CASE WHEN p.[date] LIKE '%/%' THEN TRY_CONVERT(date, p.[date], 103) ELSE TRY_CONVERT(date, p.[date], 23) END) = m.SessionDate
              AND p.source_row < m.source_row
          )
      )
      AND
      (
          TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(p.closing_hmr)),  '')) IS NOT NULL
          OR
          TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(p.starting_hmr)), '')) IS NOT NULL
      )
    ORDER BY
        (CASE WHEN p.[date] LIKE '%/%' THEN TRY_CONVERT(date, p.[date], 103) ELSE TRY_CONVERT(date, p.[date], 23) END) DESC,
        p.source_row DESC
) AS previous_reading
WHERE previous_reading.PreviousHMR IS NOT NULL
  AND NULLIF(LTRIM(RTRIM(target.starting_hmr)), '') IS NULL;
GO


/* ---------------------------------------------------------------------
   1.2B  USE THE PROVIDED OPENING_HMR FALLBACK, IF STILL BLANK
   This is kept from the original script. It runs before Total HMR is
   calculated so the final Total HMR reflects this fallback value.
   --------------------------------------------------------------------- */
UPDATE dbo.raw_fetched
SET starting_hmr = opening_hmr
WHERE NULLIF(LTRIM(RTRIM(starting_hmr)), '') IS NULL
  AND NULLIF(LTRIM(RTRIM(opening_hmr)), '') IS NOT NULL;
GO


/* ---------------------------------------------------------------------
   1.3  CALCULATE TOTAL HMR
   Rules:
   - If Opening/Starting HMR or Closing HMR is blank, NULL, invalid, or 0,
     Total HMR = 0.
   - If Closing HMR is lower than Opening/Starting HMR, Total HMR = 0.
   - Otherwise, Total HMR = Closing HMR - Opening/Starting HMR.
   This updates existing incorrect values as well as NULL values.
   (Unchanged. Total HMR is still shown on the dashboard; only the
    AVERAGE now uses HMR at diesel fill - see Part 4.)
   --------------------------------------------------------------------- */
UPDATE r
SET r.[Total HMR] = v.CalculatedTotalHMR
FROM dbo.raw_fetched AS r
CROSS APPLY
(
    SELECT
        TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(r.starting_hmr)), '')) AS OpeningHMR,
        TRY_CONVERT(DECIMAL(18,2), NULLIF(LTRIM(RTRIM(r.closing_hmr)),  '')) AS ClosingHMR
) AS h
CROSS APPLY
(
    SELECT CASE
        WHEN h.OpeningHMR IS NULL
          OR h.ClosingHMR IS NULL
          OR h.OpeningHMR = 0
          OR h.ClosingHMR = 0
          OR h.ClosingHMR < h.OpeningHMR
            THEN CONVERT(DECIMAL(18,2), 0)
        ELSE h.ClosingHMR - h.OpeningHMR
    END
) AS v(CalculatedTotalHMR)
WHERE r.[Total HMR] IS NULL
   OR r.[Total HMR] <> v.CalculatedTotalHMR;
GO

/* #####################################################################
   PART 2 - DATA QUALITY CHECK
   ##################################################################### */

/* ---------------------------------------------------------------------
   2.1  COUNT MISSING / INVALID VALUES
   --------------------------------------------------------------------- */
SELECT
    COUNT(*) AS Total_Rows,

    SUM(CASE WHEN TRY_CONVERT(date, [date], 23) IS NULL
             THEN 1 ELSE 0 END) AS Invalid_Or_Missing_Date,

    SUM(CASE WHEN NULLIF(LTRIM(RTRIM(uid)), '') IS NULL
             THEN 1 ELSE 0 END) AS Missing_UID,

    SUM(CASE WHEN NULLIF(LTRIM(RTRIM(starting_hmr)), '') IS NULL
             THEN 1 ELSE 0 END) AS Missing_Opening_HMR,

    SUM(CASE WHEN NULLIF(LTRIM(RTRIM(closing_hmr)), '') IS NULL
             THEN 1 ELSE 0 END) AS Missing_Closing_HMR,

    SUM(CASE WHEN [Total HMR] IS NULL
             THEN 1 ELSE 0 END) AS Missing_Total_HMR,

    SUM(CASE WHEN TRY_CONVERT(DECIMAL(18,2),
                  NULLIF(LTRIM(RTRIM(diesel_issued_ltr)), '')) IS NULL
             THEN 1 ELSE 0 END) AS Missing_Or_Invalid_Diesel,

    -- NEW: rows that recorded the HMR at the time of the diesel fill
    SUM(CASE WHEN TRY_CONVERT(DECIMAL(18,2),
                  NULLIF(LTRIM(RTRIM(CAST(hmr_at_diesel_fill AS VARCHAR(50)))), '')) > 0
             THEN 1 ELSE 0 END) AS Rows_With_HMR_At_Diesel_Fill
FROM dbo.raw_fetched;
GO


/* #####################################################################
   PART 3 - CHECKS AND REPORTS (read-only)
   ##################################################################### */

/* ---------------------------------------------------------------------
   3.1  RAW DATA - ALL COLUMNS
   WHY: first look at the table after a load.
   --------------------------------------------------------------------- */
SELECT *
FROM dbo.raw_fetched
ORDER BY
    uid,
    TRY_CONVERT(DATE, [date], 23),
    source_row;
GO


/* ---------------------------------------------------------------------
   3.2  RAW DATA - ANALYSIS COLUMNS ONLY
   (the column [Total Breakdown Time] does not exist; the real one is
    breakdown_hours)
   --------------------------------------------------------------------- */
SELECT
    source_row,
    [date],
    uid,
    starting_hmr,
    closing_hmr,
    [Total HMR],
    hmr_at_diesel_fill,
    breakdown_start_time AS Opening_Breakdown,
    breakdown_end_time   AS Closing_Breakdown,
    breakdown_hours,
    diesel_issued_ltr,
    diesel_received_ltr,
    closing_kmr,
    remark
FROM dbo.raw_fetched
ORDER BY
    uid,
    TRY_CONVERT(DATE, [date], 23),
    source_row;
GO


/* ---------------------------------------------------------------------
   3.3  MONTHLY DIESEL ANALYSIS PER MACHINE
   Avg Diesel LPH = Total Diesel Issued / Total HMR
   NOTE: this is only a quick check based on Total HMR. The dashboard's
         Avg Diesel LPH now uses HMR at diesel fill instead - see 4.2B and
         dbo.vw_monthly_summary.
   --------------------------------------------------------------------- */
;WITH CleanData AS
(
    SELECT
        uid,
        TRY_CONVERT(date, [date], 23) AS SessionDate,
        TRY_CONVERT(DECIMAL(18,2),
            NULLIF(LTRIM(RTRIM(diesel_issued_ltr)), '')) AS DieselIssued,
        [Total HMR]
    FROM dbo.raw_fetched
),
MonthlySummary AS
(
    SELECT
        uid                       AS Machine_UID,
        YEAR(SessionDate)         AS Report_Year,
        MONTH(SessionDate)        AS Report_Month,
        COUNT(*)                  AS Logsheet_Entries,
        SUM(DieselIssued)         AS Total_Diesel_Issued_Ltr,
        SUM([Total HMR])          AS Total_HMR,
        SUM(CASE WHEN DieselIssued IS NULL THEN 1 ELSE 0 END) AS Entries_Missing_Diesel,
        SUM(CASE WHEN [Total HMR]  IS NULL THEN 1 ELSE 0 END) AS Entries_Missing_HMR
    FROM CleanData
    WHERE SessionDate IS NOT NULL
      AND NULLIF(LTRIM(RTRIM(uid)), '') IS NOT NULL
    GROUP BY uid, YEAR(SessionDate), MONTH(SessionDate)
)
SELECT
    Machine_UID,
    Report_Year,
    Report_Month,
    Logsheet_Entries,
    Total_Diesel_Issued_Ltr,
    Total_HMR,
    CAST(Total_Diesel_Issued_Ltr / NULLIF(Total_HMR, 0) AS DECIMAL(18,2)) AS Avg_Diesel_LPH,
    Entries_Missing_Diesel,
    Entries_Missing_HMR
FROM MonthlySummary
ORDER BY Report_Year, Report_Month, Machine_UID;
GO


/* ---------------------------------------------------------------------
   3.4  MACHINES WHERE THE DIESEL AVERAGE IS NULL
   Shows months with missing diesel, missing HMR or zero HMR.
   --------------------------------------------------------------------- */
;WITH CleanData AS
(
    SELECT
        uid,
        TRY_CONVERT(date, [date], 23) AS SessionDate,
        TRY_CONVERT(DECIMAL(18,2),
            NULLIF(LTRIM(RTRIM(diesel_issued_ltr)), '')) AS DieselIssued,
        [Total HMR]
    FROM dbo.raw_fetched
),
MonthlySummary AS
(
    SELECT
        uid                AS Machine_UID,
        YEAR(SessionDate)  AS Report_Year,
        MONTH(SessionDate) AS Report_Month,
        SUM(DieselIssued)  AS Total_Diesel_Issued_Ltr,
        SUM([Total HMR])   AS Total_HMR
    FROM CleanData
    WHERE SessionDate IS NOT NULL
      AND NULLIF(LTRIM(RTRIM(uid)), '') IS NOT NULL
    GROUP BY uid, YEAR(SessionDate), MONTH(SessionDate)
)
SELECT
    Machine_UID,
    Report_Year,
    Report_Month,
    Total_Diesel_Issued_Ltr,
    Total_HMR,
    CAST(Total_Diesel_Issued_Ltr / NULLIF(Total_HMR, 0) AS DECIMAL(18,2)) AS Avg_Diesel_LPH
FROM MonthlySummary
WHERE Total_Diesel_Issued_Ltr IS NULL
   OR Total_HMR IS NULL
   OR Total_HMR = 0
ORDER BY Report_Year, Report_Month, Machine_UID;
GO


/* ---------------------------------------------------------------------
   3.5  MONTHLY BREAKDOWN PER MACHINE (from start / end times only)
   If the end time is earlier than the start time the breakdown crossed
   midnight, so 24 hours (86400 s) are added.
   Note: the final view (Part 4) uses breakdown_hours first and falls back
   to this start/end calculation.
   --------------------------------------------------------------------- */
;WITH BreakdownData AS
(
    SELECT
        uid,
        YEAR(TRY_CONVERT(DATE, [date], 23))  AS [Year],
        MONTH(TRY_CONVERT(DATE, [date], 23)) AS [Month],
        CASE
            WHEN TRY_CONVERT(TIME, breakdown_start_time) IS NOT NULL
             AND TRY_CONVERT(TIME, breakdown_end_time)   IS NOT NULL
            THEN
                CAST(DATEDIFF(SECOND,
                              TRY_CONVERT(TIME, breakdown_start_time),
                              TRY_CONVERT(TIME, breakdown_end_time)) AS BIGINT)
                + CASE
                    WHEN TRY_CONVERT(TIME, breakdown_end_time)
                       < TRY_CONVERT(TIME, breakdown_start_time)
                    THEN 86400 ELSE 0
                  END
            ELSE NULL
        END AS BreakdownSeconds
    FROM dbo.raw_fetched
)
SELECT
    uid AS UID,
    [Year],
    [Month],
    COUNT(BreakdownSeconds) AS Breakdown_Entries,
    SUM(BreakdownSeconds)   AS Total_Breakdown_Seconds,
    CONCAT(
        SUM(BreakdownSeconds) / 3600, ':',
        RIGHT('0' + CAST((SUM(BreakdownSeconds) % 3600) / 60 AS VARCHAR(2)), 2), ':',
        RIGHT('0' + CAST(SUM(BreakdownSeconds) % 60 AS VARCHAR(2)), 2)
    ) AS Total_Breakdown_HH_MM_SS
FROM BreakdownData
WHERE BreakdownSeconds IS NOT NULL
  AND uid IS NOT NULL
  AND [Year] IS NOT NULL
GROUP BY uid, [Year], [Month]
ORDER BY [Year], [Month], uid;
GO


/* #####################################################################
   PART 4 - DASHBOARD VIEW  (dbo.vw_monthly_summary)

   This is the FINAL monthly summary per machine. The Streamlit dashboard
   reads it with: SELECT * FROM dbo.vw_monthly_summary

   Rules built into the view
   -------------------------------------------------------------------
   Total HMR        sum of [Total HMR]; shown as 0 when the machine has
                    a Total KMR for the month (KMR machines)
                    (UNCHANGED - still shown as before)
   Total KMR        sum of row-wise KMR runs, where
                    run = closing_kmr - previous closing_kmr of the same
                    UID (LAG, blank readings skipped). The first reading
                    of a machine has no earlier reading, so it gives NULL.
   Total Diesel     sum of diesel_issued_ltr (all fills, as before)
   Avg Diesel LPH   CHANGED. Diesel issued / Total HMR at diesel
                    (hour-based machines only; blank for KMR machines)
                      HMR at diesel of a fill = this fill's
                      hmr_at_diesel_fill - the previous RECORDED
                      hmr_at_diesel_fill of the same machine
                      (blank / 0 readings are skipped).
                    A fill is used in the average only when it has a
                    previous recorded reading, the run is above zero
                    (the HMR did not go backwards or stand still) and
                    diesel was issued. The fill is counted in the month
                    of its own date.
                    Why only those fills: the first fill of a machine has
                    no earlier reading, so its litres would have no hours
                    to divide by and would push the average up.
   Avg KMPL         Total KMR / Total Diesel (KMR machines only)
   Breakdown        breakdown_hours first (number = hours, time = H:M:S);
                    if blank, falls back to breakdown start/end times
   Doc              PO number(s) linked to the machine, taken from the
                    dbo.uid_po_map table (shows 'Not mapped' if none)
   Month Start      1st of the month, as a real date (for charts)
   Breakdown Hours  breakdown as a number of hours (for charts)
   Total HMR at Diesel  NEW (last column). Sum of the HMR at diesel of the
                    fills used in the average = the denominator.
   Diesel Used for Avg  NEW (last column). Litres of those same fills =
                    the numerator.  Avg Diesel LPH = this / Total HMR at Diesel.

   Keep the view name and column names the same, or the dashboard table
   will stop working. (New columns were only added at the end.)
   ##################################################################### */

/* ---------------------------------------------------------------------
   4.0  UID -> PO MAPPING TABLE  (create once)
   WHY: the logsheet only knows the machine (UID); the PO number comes from
        the PO register. This small table links the two. One machine can
        have several POs (one row per PO), and one PO can cover several
        machines. It is filled by load_uid_po_map.py from an Excel sheet,
        so the view can show the POs in the [Doc] column.
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.uid_po_map', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.uid_po_map
    (
        UID       NVARCHAR(200) NOT NULL,
        PO_Number NVARCHAR(100) NOT NULL,
        CONSTRAINT PK_uid_po_map PRIMARY KEY (UID, PO_Number)
    );
END;
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.uid_po_map') AND name = 'IX_uid_po_map_uid')
    CREATE NONCLUSTERED INDEX IX_uid_po_map_uid ON dbo.uid_po_map (UID) INCLUDE (PO_Number);
GO


/* ---------------------------------------------------------------------
   4.0B  dbo.vw_hmr_fill_runs   (NEW)
   WHY: one place that works out, for every logsheet row that recorded an
        HMR at the diesel fill:
            Prev_HMR_At_Fill  the previous RECORDED value of the same UID
                              (blank and 0 readings are skipped, and the
                              search goes back across months)
            HMR_Run           HMR_At_Fill - Prev_HMR_At_Fill
                              (NULL when there is no previous reading or
                               the value went down)
            Counts_For_Average  1 when the run is above 0 and diesel was
                              issued on that row, otherwise 0
        The monthly view adds these up per machine and month, and
        section 4.2B lets you read them row by row.
   Order: date, then source_row (same rule as the KMR run).
   Needs SQL Server 2022 (LAG ... IGNORE NULLS), like the rest of this file.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.vw_hmr_fill_runs
AS
WITH Fills AS
(
    SELECT
        NULLIF(LTRIM(RTRIM(uid)), '')                          AS UID,
        source_row,
        TRY_CONVERT(DATE, [date], 23)                          AS EntryDate,
        -- 0 is treated as "not recorded", the same way Total HMR treats 0
        NULLIF(
            TRY_CONVERT(DECIMAL(18,2),
                NULLIF(LTRIM(RTRIM(CAST(hmr_at_diesel_fill AS VARCHAR(50)))), '')),
            0)                                                 AS HMR_At_Fill,
        TRY_CONVERT(DECIMAL(18,2),
            NULLIF(LTRIM(RTRIM(CAST(diesel_issued_ltr AS VARCHAR(50)))), ''))
                                                               AS Diesel_Issued
    FROM dbo.raw_fetched
),
Chained AS
(
    SELECT
        UID,
        source_row,
        EntryDate,
        HMR_At_Fill,
        Diesel_Issued,
        LAG(HMR_At_Fill) IGNORE NULLS
            OVER (PARTITION BY UID ORDER BY EntryDate, source_row) AS Prev_HMR_At_Fill
    FROM Fills
    WHERE UID IS NOT NULL
      AND EntryDate IS NOT NULL
),
Runs AS
(
    SELECT
        *,
        CASE
            WHEN HMR_At_Fill IS NOT NULL
             AND Prev_HMR_At_Fill IS NOT NULL
             AND HMR_At_Fill >= Prev_HMR_At_Fill
            THEN HMR_At_Fill - Prev_HMR_At_Fill
        END AS HMR_Run
    FROM Chained
)
SELECT
    UID,
    EntryDate,
    DATEFROMPARTS(YEAR(EntryDate), MONTH(EntryDate), 1)       AS [Month Start],
    source_row,
    Prev_HMR_At_Fill,
    HMR_At_Fill,
    HMR_Run,
    Diesel_Issued,
    CASE WHEN HMR_Run > 0 AND Diesel_Issued > 0 THEN 1 ELSE 0 END AS Counts_For_Average
FROM Runs;
GO


/* ---------------------------------------------------------------------
   4.1  CREATE / UPDATE THE VIEW
   CREATE OR ALTER VIEW must be the first statement in its batch (hence
   the GO above it) and the view cannot contain ORDER BY.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.vw_monthly_summary
AS
WITH Base AS
(
    SELECT
        uid AS UID,
        source_row,
        TRY_CONVERT(DATE, [date], 23)                       AS DateValue,
        TRY_CONVERT(DECIMAL(18,2), [Total HMR])             AS HMR_Value,
        TRY_CONVERT(DECIMAL(18,2), closing_kmr)             AS Closing_KMR,
        TRY_CONVERT(DECIMAL(18,2),
            NULLIF(LTRIM(RTRIM(diesel_issued_ltr)), ''))    AS Diesel_Value,

        -- breakdown from the main column -> seconds
        -- (a plain number is hours, a time is H:M:S)
        COALESCE(
            TRY_CONVERT(DECIMAL(18,4),
                NULLIF(LTRIM(RTRIM(CAST(breakdown_hours AS VARCHAR(50)))), '')) * 3600,
            DATEDIFF(SECOND, CAST('00:00:00' AS TIME),
                TRY_CONVERT(TIME, CAST(breakdown_hours AS VARCHAR(50))))
        )                                                   AS Main_BD_Seconds,

        -- backup: breakdown from start / end times
        CASE
            WHEN TRY_CONVERT(TIME, breakdown_start_time) IS NOT NULL
             AND TRY_CONVERT(TIME, breakdown_end_time)   IS NOT NULL
            THEN
                DATEDIFF(SECOND,
                         TRY_CONVERT(TIME, breakdown_start_time),
                         TRY_CONVERT(TIME, breakdown_end_time))
                + CASE
                    WHEN TRY_CONVERT(TIME, breakdown_end_time)
                       < TRY_CONVERT(TIME, breakdown_start_time)
                    THEN 86400 ELSE 0
                  END
            ELSE NULL
        END                                                 AS Calc_BD_Seconds
    FROM dbo.raw_fetched
),
MonthlyData AS
(
    SELECT
        UID,
        YEAR(DateValue)  AS [Year],
        MONTH(DateValue) AS [Month],
        HMR_Value,
        Closing_KMR
          - LAG(Closing_KMR) IGNORE NULLS
                OVER (PARTITION BY UID ORDER BY DateValue, source_row)
                                                            AS KMR_Value,
        Diesel_Value,
        COALESCE(Main_BD_Seconds, Calc_BD_Seconds)          AS Breakdown_Seconds
    FROM Base
),
Summary AS
(
    SELECT
        UID,
        [Year],
        [Month],
        SUM(HMR_Value)                         AS Sum_HMR,
        SUM(KMR_Value)                         AS Sum_KMR,
        SUM(Diesel_Value)                      AS Sum_Diesel,
        CAST(SUM(Breakdown_Seconds) AS BIGINT) AS Sum_BD_Seconds
    FROM MonthlyData
    WHERE UID IS NOT NULL
      AND [Year] IS NOT NULL
    GROUP BY UID, [Year], [Month]
),
FillMonthly AS
(
    -- NEW: HMR at diesel (the run between two recorded fills) and the litres
    -- of those same fills, added up per machine and month.
    SELECT
        UID,
        [Month Start],
        SUM(CASE WHEN Counts_For_Average = 1 THEN HMR_Run       END) AS Fill_HMR,
        SUM(CASE WHEN Counts_For_Average = 1 THEN Diesel_Issued END) AS Fill_Diesel
    FROM dbo.vw_hmr_fill_runs
    GROUP BY UID, [Month Start]
),
Final AS
(
    SELECT
        s.*,
        fm.Fill_HMR,
        fm.Fill_Diesel,
        CASE WHEN ISNULL(s.Sum_KMR, 0) <> 0 THEN 0 ELSE s.Sum_HMR END AS Final_HMR
    FROM Summary AS s
    LEFT JOIN FillMonthly AS fm
           ON fm.UID = LTRIM(RTRIM(s.UID))
          AND fm.[Month Start] = DATEFROMPARTS(s.[Year], s.[Month], 1)
)
SELECT
    f.UID,
    f.[Year],
    f.[Month],
    DATEFROMPARTS(f.[Year], f.[Month], 1)                         AS [Month Start],
    CAST(f.Final_HMR  AS DECIMAL(18,2))                           AS [Total HMR],
    CAST(f.Sum_KMR    AS DECIMAL(18,2))                           AS [Total KMR],
    CAST(f.Sum_Diesel AS DECIMAL(18,2))                           AS [Total Diesel Issued],
    -- CHANGED: Diesel issued / Total HMR at diesel (hour-based machines only)
    CASE WHEN ISNULL(f.Sum_KMR, 0) <> 0
         THEN NULL
         ELSE CAST(f.Fill_Diesel / NULLIF(f.Fill_HMR, 0) AS DECIMAL(18,2))
    END                                                           AS [Avg Diesel LPH],
    CASE WHEN ISNULL(f.Sum_KMR, 0) <> 0
         THEN CAST(f.Sum_KMR / NULLIF(f.Sum_Diesel, 0) AS DECIMAL(18,2))
         ELSE NULL
    END                                                           AS [Avg KMPL],
    CAST(ISNULL(f.Sum_BD_Seconds, 0) / 3600.0 AS DECIMAL(18,2))   AS [Breakdown Hours],
    CASE WHEN f.Sum_BD_Seconds IS NULL
         THEN '0:00:00'
         ELSE CONCAT(
                f.Sum_BD_Seconds / 3600, ':',
                RIGHT('0' + CAST((f.Sum_BD_Seconds % 3600) / 60 AS VARCHAR(2)), 2), ':',
                RIGHT('0' + CAST(f.Sum_BD_Seconds % 60 AS VARCHAR(2)), 2))
    END                                                           AS [Total Breakdown],
    ISNULL(po.Doc, 'Not mapped')                                  AS [Doc],
    -- NEW columns (added at the end so nothing existing moves)
    CAST(f.Fill_HMR    AS DECIMAL(18,2))                          AS [Total HMR at Diesel],
    CAST(f.Fill_Diesel AS DECIMAL(18,2))                          AS [Diesel Used for Avg]
FROM Final AS f
LEFT JOIN
(
    SELECT
        UID,
        STRING_AGG(PO_Number, ', ') WITHIN GROUP (ORDER BY PO_Number) AS Doc
    FROM dbo.uid_po_map
    GROUP BY UID
) AS po
    ON po.UID = LTRIM(RTRIM(f.UID));
GO


/* ---------------------------------------------------------------------
   4.2  CHECK THE VIEW
   --------------------------------------------------------------------- */
SELECT *
FROM dbo.vw_monthly_summary
ORDER BY [Month Start], UID;
GO


/* ---------------------------------------------------------------------
   4.2B HMR AT DIESEL FILL - ROW BY ROW AUDIT   (NEW)
   WHY: shows, for every fill that recorded an HMR, the previous recorded
        HMR at diesel fill of the same machine, the run between them and
        whether that fill is used in the average.
   Add  WHERE UID = '...'  to look at one machine.
   --------------------------------------------------------------------- */
SELECT
    UID,
    EntryDate,
    source_row,
    Prev_HMR_At_Fill,
    HMR_At_Fill       AS Current_HMR_At_Fill,
    HMR_Run           AS Total_HMR_At_Diesel_For_This_Fill,
    Diesel_Issued,
    CAST(Diesel_Issued / NULLIF(HMR_Run, 0) AS DECIMAL(18,2)) AS LPH_For_This_Fill,
    Counts_For_Average
FROM dbo.vw_hmr_fill_runs
WHERE HMR_At_Fill IS NOT NULL
ORDER BY UID, EntryDate, source_row;
GO


/* ---------------------------------------------------------------------
   4.3  CHECK THE PO MAPPING
   (a) machines in the data that have no PO yet
   (b) PO rows whose UID is not in the data (usually a spelling difference)
   --------------------------------------------------------------------- */
SELECT DISTINCT LTRIM(RTRIM(r.uid)) AS UID_Without_PO
FROM dbo.raw_fetched AS r
WHERE NULLIF(LTRIM(RTRIM(r.uid)), '') IS NOT NULL
  AND NOT EXISTS (SELECT 1 FROM dbo.uid_po_map AS m WHERE m.UID = LTRIM(RTRIM(r.uid)))
ORDER BY 1;
GO

SELECT m.UID AS Mapped_UID_Not_In_Data, m.PO_Number
FROM dbo.uid_po_map AS m
WHERE NOT EXISTS (SELECT 1 FROM dbo.raw_fetched AS r WHERE LTRIM(RTRIM(r.uid)) = m.UID)
ORDER BY m.UID;
GO


/* =====================================================================
   ANALYSIS - BREAKDOWN vs ALLOWED LIMIT (per machine, per month)
   Database : logsheet_analysis      Source : dbo.raw_fetched

   QUESTION: is each machine exceeding the maximum breakdown time it is
             allowed per month?

   WHY IT MATTERS: the client contract (PO) allows a fixed number of
   breakdown hours per month. Hours above that limit are normally
   deducted from billing, so this is a direct money risk.

   WHAT YOU NEED TO PROVIDE: the allowed hours per machine.
   Today they are not in SQL, so they go into a small table,
   dbo.breakdown_limit (UID, Allowed_Hours). Fill it with
   load_breakdown_limits.py. Later, when the PO register is connected,
   the same table can be filled from the PO column
   "Monthly Breakdown Hour Allowed" - nothing else here will change.
   A machine with no limit shows "Limit not set" (it is NOT hidden).

   OBJECTS CREATED (run this whole file once)
   1. breakdown_limit          table  - allowed hours per machine
   2. vw_breakdown_rows        view   - breakdown seconds for every logsheet row
   3. vw_breakdown_events      view   - each breakdown (date, hours, remark)
   4. vw_breakdown_monthly     view   - monthly total vs limit + status

   BREAKDOWN HOURS RULE (same as the Monthly Summary view)
   - the breakdown_hours column is used first
       (a plain number = hours, a time like 02:30:00 = H:M:S)
   - if it is blank, start/end time is used; an end time earlier than
     the start time means the breakdown crossed midnight (+24 hours)

   STATUS RULE
   - Exceeded       monthly breakdown hours  > allowed hours
   - Near limit     80% or more of the allowed hours (early warning)
   - Within limit   below 80%
   - Limit not set  no allowed hours entered for that machine
   ===================================================================== */
USE logsheet_analysis;
GO


/* ---------------------------------------------------------------------
   1. LIMIT TABLE
   --------------------------------------------------------------------- */
IF OBJECT_ID('dbo.breakdown_limit', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.breakdown_limit
    (
        UID           NVARCHAR(200) NOT NULL PRIMARY KEY,
        Allowed_Hours DECIMAL(9,2)  NOT NULL
    );
END;
GO


/* ---------------------------------------------------------------------
   2. vw_breakdown_rows
   WHY: one place that works out the breakdown time of every logsheet row,
        so the events list and the monthly total always agree.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.vw_breakdown_rows
AS
SELECT
    NULLIF(LTRIM(RTRIM(r.uid)), '')         AS UID,
    TRY_CONVERT(DATE, r.[date], 23)         AS EntryDate,
    r.source_row,
    r.breakdown_start_time                  AS Start_Time,
    r.breakdown_end_time                    AS End_Time,
    r.remark                                AS Remark,
    b.Breakdown_Seconds
FROM dbo.raw_fetched AS r
CROSS APPLY
(
    SELECT COALESCE(
        -- 1) main column: number = hours
        TRY_CONVERT(DECIMAL(18,4),
            NULLIF(LTRIM(RTRIM(CAST(r.breakdown_hours AS VARCHAR(50)))), '')) * 3600,
        -- 2) main column: time = H:M:S
        DATEDIFF(SECOND, CAST('00:00:00' AS TIME),
            TRY_CONVERT(TIME, CAST(r.breakdown_hours AS VARCHAR(50)))),
        -- 3) backup: start / end time
        CASE
            WHEN TRY_CONVERT(TIME, r.breakdown_start_time) IS NOT NULL
             AND TRY_CONVERT(TIME, r.breakdown_end_time)   IS NOT NULL
            THEN DATEDIFF(SECOND,
                          TRY_CONVERT(TIME, r.breakdown_start_time),
                          TRY_CONVERT(TIME, r.breakdown_end_time))
                 + CASE
                     WHEN TRY_CONVERT(TIME, r.breakdown_end_time)
                        < TRY_CONVERT(TIME, r.breakdown_start_time)
                     THEN 86400 ELSE 0
                   END
        END
    ) AS Breakdown_Seconds
) AS b
WHERE NULLIF(LTRIM(RTRIM(r.uid)), '') IS NOT NULL
  AND TRY_CONVERT(DATE, r.[date], 23) IS NOT NULL;
GO


/* ---------------------------------------------------------------------
   3. vw_breakdown_events
   WHY: the monthly table says "52 hours"; this shows WHICH days made it
        up and the remark (usually the cause) - the evidence you need
        when a client disputes or you dispute a deduction.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.vw_breakdown_events
AS
SELECT
    UID,
    EntryDate                                              AS [Date],
    DATEFROMPARTS(YEAR(EntryDate), MONTH(EntryDate), 1)    AS [Month Start],
    CAST(Breakdown_Seconds / 3600.0 AS DECIMAL(9,2))       AS [Breakdown Hours],
    Start_Time                                             AS [Start Time],
    End_Time                                               AS [End Time],
    Remark
FROM dbo.vw_breakdown_rows
WHERE Breakdown_Seconds > 0;
GO


/* ---------------------------------------------------------------------
   4. vw_breakdown_monthly  (the table shown on the dashboard)
   WHY: adds up each machine's breakdown per month and compares it with
        its allowed hours. Machines with no breakdown still appear
        (0 hours), and machines with no limit are flagged, not dropped.
   --------------------------------------------------------------------- */
CREATE OR ALTER VIEW dbo.vw_breakdown_monthly
AS
WITH Monthly AS
(
    SELECT
        UID,
        YEAR(EntryDate)  AS Yr,
        MONTH(EntryDate) AS Mth,
        CAST(SUM(ISNULL(Breakdown_Seconds, 0)) / 3600.0 AS DECIMAL(9,2)) AS Hrs,
        SUM(CASE WHEN Breakdown_Seconds > 0 THEN 1 ELSE 0 END)           AS Events
    FROM dbo.vw_breakdown_rows
    GROUP BY UID, YEAR(EntryDate), MONTH(EntryDate)
)
SELECT
    m.UID,
    m.Yr                                         AS [Year],
    m.Mth                                        AS [Month],
    DATEFROMPARTS(m.Yr, m.Mth, 1)                AS [Month Start],
    m.Hrs                                        AS [Breakdown Hours],
    m.Events                                     AS [Breakdown Events],
    l.Allowed_Hours                              AS [Allowed Hours],
    CASE
        WHEN l.Allowed_Hours IS NULL THEN NULL
        WHEN m.Hrs > l.Allowed_Hours THEN CAST(m.Hrs - l.Allowed_Hours AS DECIMAL(9,2))
        ELSE CAST(0 AS DECIMAL(9,2))
    END                                          AS [Exceeded By Hours],
    CASE
        WHEN l.Allowed_Hours IS NULL OR l.Allowed_Hours = 0 THEN NULL
        ELSE CAST(100.0 * m.Hrs / l.Allowed_Hours AS DECIMAL(9,1))
    END                                          AS [Used %],
    CASE
        WHEN l.Allowed_Hours IS NULL                          THEN 'Limit not set'
        WHEN m.Hrs > l.Allowed_Hours                          THEN 'Exceeded'
        WHEN m.Hrs > 0 AND m.Hrs >= 0.8 * l.Allowed_Hours     THEN 'Near limit'
        ELSE 'Within limit'
    END                                          AS [Limit Status]
FROM Monthly AS m
LEFT JOIN dbo.breakdown_limit AS l
       ON l.UID = m.UID;
GO


/* ---------------------------------------------------------------------
   CHECKS
   --------------------------------------------------------------------- */
-- Machines with the most breakdown first
SELECT *
FROM dbo.vw_breakdown_monthly
ORDER BY [Breakdown Hours] DESC, UID;
GO

-- Exact breakdown events (add a WHERE UID = '...' to look at one machine)
SELECT *
FROM dbo.vw_breakdown_events
ORDER BY UID, [Date];
GO


--Machine Transport

USE logsheet_analysis;
GO

-- Compare raw data with the dashboard summary
WITH RawMonthly AS
(
    SELECT
        uid AS UID,
        YEAR(TRY_CONVERT(date, [date], 23)) AS [Year],
        MONTH(TRY_CONVERT(date, [date], 23)) AS [Month],
        SUM(TRY_CONVERT(decimal(18,2), [Total HMR])) AS Raw_Total_HMR,
        SUM(TRY_CONVERT(decimal(18,2), diesel_issued_ltr))
            AS Raw_Total_Diesel
    FROM dbo.raw_fetched
    WHERE TRY_CONVERT(date, [date], 23) >= '2026-09-01'
      AND TRY_CONVERT(date, [date], 23) <  '2026-10-01'
    GROUP BY
        uid,
        YEAR(TRY_CONVERT(date, [date], 23)),
        MONTH(TRY_CONVERT(date, [date], 23))
)
SELECT
    r.UID,
    r.[Year],
    r.[Month],
    r.Raw_Total_HMR,
    v.[Total HMR] AS View_Total_HMR,
    r.Raw_Total_Diesel,
    v.[Total Diesel Issued] AS View_Total_Diesel
FROM RawMonthly AS r
LEFT JOIN dbo.vw_monthly_summary AS v
    ON v.UID = r.UID
   AND v.[Year] = r.[Year]
   AND v.[Month] = r.[Month]
ORDER BY r.UID;



/* ---------------------------------------------------------------------
   vw_clean: one row per site file + machine + date + shift.
   CHANGE: a row WITH diesel is preferred; after that, the latest row.
   Before this, a later blank row replaced the row holding the diesel.
   Needs dbo.vw_typed (created by create_views.sql).
   --------------------------------------------------------------------- */
USE logsheet_analysis;
GO

CREATE OR ALTER VIEW dbo.vw_clean
AS
SELECT *
FROM (
    SELECT t.*,
           ROW_NUMBER() OVER (
               PARTITION BY t.site_file, t.uid, t.log_date, t.shift
               ORDER BY CASE WHEN t.diesel_issued > 0 THEN 0 ELSE 1 END,  -- diesel rows first
                        t.source_row DESC                                 -- then the latest
           ) AS rn
    FROM dbo.vw_typed AS t
    WHERE t.log_date IS NOT NULL
) AS x
WHERE x.rn = 1;
GO


/* ============================================================================
   DASHBOARD ANALYSIS  -  the SQL behind the Analysis tab
   Needs (run these first, once):  create_views.sql   and   month_on_month.sql

   YOUR RULE: every analysis is calculated here in SQL; the dashboard only displays it.

   WHAT THIS CREATES
     ref_setting          small settings table (the default breakdown limit lives here)
     ref_breakdown_limit  machine-specific breakdown limits  (only the EXCEPTIONS - not 58 rows)
     vw_data_coverage     can I trust this month's numbers?            (Data Coverage tab)
     vw_breakdown_watch   which machines exceed the allowed breakdown  (Breakdown Watchlist tab)
     vw_diesel_efficiency which machines burn unusually more diesel    (Diesel Efficiency tab)
   (the Month-on-Month tab reads vw_kpi_mom from month_on_month.sql)

   RUN: File > Open, click in the window, nothing highlighted, press F5.  Safe to run again.
   ============================================================================ */
USE logsheet_analysis;
GO
SET NOCOUNT ON;
GO

/* ---------------------------------------------------------------- TABLES */
IF OBJECT_ID('dbo.ref_setting') IS NULL
CREATE TABLE dbo.ref_setting (
    setting_key    NVARCHAR(60)  NOT NULL PRIMARY KEY,
    setting_value  NVARCHAR(100) NOT NULL,
    updated_at     DATETIME2     NOT NULL CONSTRAINT DF_ref_setting_upd DEFAULT SYSDATETIME()
);
GO

/* The default allowed breakdown hours per machine per month.
   24 is only a PLACEHOLDER so the watchlist works on day one - change it in the dashboard
   (Analysis > Breakdown Watchlist) to your real rule. */
IF NOT EXISTS (SELECT 1 FROM dbo.ref_setting WHERE setting_key = 'breakdown_default_hours')
    INSERT INTO dbo.ref_setting (setting_key, setting_value) VALUES ('breakdown_default_hours', '24');
GO

/* Only machines that differ from the default need a row here. */
IF OBJECT_ID('dbo.ref_breakdown_limit') IS NULL
CREATE TABLE dbo.ref_breakdown_limit (
    uid         NVARCHAR(200) NOT NULL PRIMARY KEY,
    max_hours   DECIMAL(8,2)  NOT NULL CONSTRAINT CK_bl_not_negative CHECK (max_hours >= 0),
    note        NVARCHAR(200) NULL,
    updated_at  DATETIME2     NOT NULL CONSTRAINT DF_bl_upd DEFAULT SYSDATETIME()
);
GO

/* ============================================================================
   DASHBOARD ANALYSIS  -  the SQL behind the Analysis tab
   Needs (run these first, once):  create_views.sql   and   month_on_month.sql

   YOUR RULE: every analysis is calculated here in SQL; the dashboard only displays it.

   WHAT THIS CREATES
     ref_setting          small settings table (the default breakdown limit lives here)
     ref_breakdown_limit  machine-specific breakdown limits  (only the EXCEPTIONS - not 58 rows)
     vw_data_coverage     can I trust this month's numbers?            (Data Coverage tab)
     vw_breakdown_watch   which machines exceed the allowed breakdown  (Breakdown Watchlist tab)
     vw_diesel_efficiency which machines burn unusually more diesel    (Diesel Efficiency tab)
   (the Month-on-Month tab reads vw_kpi_mom from month_on_month.sql)

   RUN: File > Open, click in the window, nothing highlighted, press F5.  Safe to run again.
   ============================================================================ */
USE logsheet_analysis;
GO
SET NOCOUNT ON;
GO

/* ---------------------------------------------------------------- TABLES */
IF OBJECT_ID('dbo.ref_setting') IS NULL
CREATE TABLE dbo.ref_setting (
    setting_key    NVARCHAR(60)  NOT NULL PRIMARY KEY,
    setting_value  NVARCHAR(100) NOT NULL,
    updated_at     DATETIME2     NOT NULL CONSTRAINT DF_ref_setting_upd DEFAULT SYSDATETIME()
);
GO

/* The default allowed breakdown hours per machine per month.
   24 is only a PLACEHOLDER so the watchlist works on day one - change it in the dashboard
   (Analysis > Breakdown Watchlist) to your real rule. */
IF NOT EXISTS (SELECT 1 FROM dbo.ref_setting WHERE setting_key = 'breakdown_default_hours')
    INSERT INTO dbo.ref_setting (setting_key, setting_value) VALUES ('breakdown_default_hours', '24');
GO

/* Only machines that differ from the default need a row here. */
IF OBJECT_ID('dbo.ref_breakdown_limit') IS NULL
CREATE TABLE dbo.ref_breakdown_limit (
    uid         NVARCHAR(200) NOT NULL PRIMARY KEY,
    max_hours   DECIMAL(8,2)  NOT NULL CONSTRAINT CK_bl_not_negative CHECK (max_hours >= 0),
    note        NVARCHAR(200) NULL,
    updated_at  DATETIME2     NOT NULL CONSTRAINT DF_bl_upd DEFAULT SYSDATETIME()
);
GO


/* ----------------------------------------------------------------- VIEWS */

/* DATA COVERAGE  -  per machine per month
   days_coverage_pct : days with at least one entry / days that should have an entry. For the latest,
                       unfinished month the expected days stop at the last date found in the data.
   hmr_coverage_pct  : entries where Total HMR could be worked out / all entries.
   status            : Good (both >= 90%), Poor (either < 70%), otherwise Check.
   Diesel is NOT counted as missing: it is only issued every 3-5 days, so most rows have none. */
CREATE OR ALTER VIEW dbo.vw_data_coverage AS
WITH latest AS (SELECT MAX(log_date) AS d FROM dbo.vw_clean),
m AS (
    SELECT h.uid,
           DATEFROMPARTS(YEAR(h.log_date), MONTH(h.log_date), 1)                AS month_start,
           COUNT(*)                                                             AS entries,
           COUNT(DISTINCT h.log_date)                                           AS days_logged,
           SUM(CASE WHEN h.total_hmr IS NULL THEN 1 ELSE 0 END)                 AS entries_without_hmr,
           COUNT(CASE WHEN h.diesel_issued > 0 THEN 1 END)                      AS diesel_fills
    FROM dbo.vw_hmr h
    GROUP BY h.uid, DATEFROMPARTS(YEAR(h.log_date), MONTH(h.log_date), 1)
)
SELECT m.uid, m.month_start, m.entries, m.days_logged, e.days_expected,
       m.entries_without_hmr, m.diesel_fills,
       p.days_coverage_pct, p.hmr_coverage_pct,
       CASE WHEN p.days_coverage_pct >= 90 AND p.hmr_coverage_pct >= 90 THEN 'Good'
            WHEN p.days_coverage_pct <  70 OR  p.hmr_coverage_pct <  70 THEN 'Poor'
            ELSE 'Check' END AS status
FROM m
CROSS JOIN latest l
CROSS APPLY (SELECT DATEDIFF(DAY, m.month_start,
                             CASE WHEN EOMONTH(m.month_start) > l.d THEN l.d ELSE EOMONTH(m.month_start) END) + 1
                    AS days_expected) e
CROSS APPLY (SELECT CAST(CASE WHEN 100.0 * m.days_logged / NULLIF(e.days_expected, 0) > 100 THEN 100
                              ELSE 100.0 * m.days_logged / NULLIF(e.days_expected, 0) END AS decimal(5,1)) AS days_coverage_pct,
                    CAST(100.0 * (m.entries - m.entries_without_hmr) / NULLIF(m.entries, 0) AS decimal(5,1)) AS hmr_coverage_pct) p;
GO

/* BREAKDOWN WATCHLIST  -  breakdown hours against the allowed limit
   limit = the machine's own limit if it has one, otherwise the default.
   NEAR LIMIT = at 80% of the limit or more.  OVER LIMIT = above the limit. */
CREATE OR ALTER VIEW dbo.vw_breakdown_watch AS
SELECT k.uid, k.month_start,
       COALESCE(k.total_breakdown_hours, 0)                                   AS breakdown_hours,
       k.breakdown_events,
       COALESCE(l.max_hours, s.default_hours)                                 AS limit_hours,
       CASE WHEN l.uid IS NOT NULL THEN 'Machine-specific' ELSE 'Default' END AS limit_source,
       COALESCE(k.total_breakdown_hours, 0) - COALESCE(l.max_hours, s.default_hours) AS over_by_hours,
       CAST(100.0 * COALESCE(k.total_breakdown_hours, 0)
            / NULLIF(COALESCE(l.max_hours, s.default_hours), 0) AS decimal(7,1)) AS pct_of_limit,
       CASE WHEN COALESCE(l.max_hours, s.default_hours) IS NULL THEN 'No limit set'
            WHEN COALESCE(k.total_breakdown_hours, 0) >  COALESCE(l.max_hours, s.default_hours)       THEN 'OVER LIMIT'
            WHEN COALESCE(k.total_breakdown_hours, 0) >= 0.8 * COALESCE(l.max_hours, s.default_hours) THEN 'NEAR LIMIT'
            ELSE 'Within limit' END                                           AS status
FROM dbo.vw_kpi_monthly k
LEFT JOIN dbo.ref_breakdown_limit l ON l.uid = k.uid
OUTER APPLY (SELECT TOP 1 TRY_CAST(setting_value AS decimal(8,2)) AS default_hours
             FROM dbo.ref_setting WHERE setting_key = 'breakdown_default_hours') s;
GO

/* DIESEL EFFICIENCY  -  litres per running hour against the fleet median of the same month.
   vs_median_pct = how far above (+) or below (-) the median this machine is.
   NOTE: the median is across ALL machine types. Comparing like with like (cranes with cranes) needs the
   machine-type list from logsheet_cost_profit.sql - a later improvement. */
CREATE OR ALTER VIEW dbo.vw_diesel_efficiency AS
SELECT x.*,
       CAST(100.0 * (x.diesel_per_hmr - x.fleet_median) / NULLIF(x.fleet_median, 0) AS decimal(7,1)) AS vs_median_pct
FROM (
    SELECT m.uid, m.month_start, m.total_hmr, m.total_diesel_ltr, m.diesel_per_hmr,
           CAST(100.0 * (m.entries - m.entries_missing_hmr) / NULLIF(m.entries, 0) AS decimal(5,1)) AS hmr_coverage_pct,
           CAST(PERCENTILE_CONT(0.5) WITHIN GROUP (ORDER BY m.diesel_per_hmr)
                OVER (PARTITION BY m.month_start) AS decimal(10,3))                                  AS fleet_median
    FROM dbo.vw_kpi_monthly m
    WHERE m.diesel_per_hmr IS NOT NULL
) x;
GO


/* ---------------------------------------------------------------------
   CHECK: machines where raw diesel and report diesel differ
   --------------------------------------------------------------------- */
;WITH raw_total AS
(
    SELECT LTRIM(RTRIM(uid)) AS uid,
           DATEFROMPARTS(YEAR(d), MONTH(d), 1) AS month_start,
           SUM(TRY_CONVERT(decimal(18,2), diesel_issued_ltr)) AS raw_diesel
    FROM dbo.raw_fetched
    CROSS APPLY (SELECT TRY_CONVERT(date, [date], 23) AS d) AS x
    WHERE d IS NOT NULL
    GROUP BY LTRIM(RTRIM(uid)), DATEFROMPARTS(YEAR(d), MONTH(d), 1)
)
SELECT r.uid, r.month_start, r.raw_diesel,
       k.total_diesel_ltr AS report_diesel,
       r.raw_diesel - ISNULL(k.total_diesel_ltr, 0) AS missing_ltr
FROM raw_total AS r
LEFT JOIN dbo.vw_kpi_monthly AS k
       ON LTRIM(RTRIM(k.uid)) = r.uid AND k.month_start = r.month_start
WHERE ABS(r.raw_diesel - ISNULL(k.total_diesel_ltr, 0)) > 0.01
ORDER BY r.month_start, missing_ltr DESC;
GO


/* ---------------------------------------------------------------------
   vw_diesel_hmr_monthly : read by the dashboard's diesel table.
   CHANGE: for each machine + date + shift, the row used for HOURS and the
   row used for DIESEL are chosen separately, so a later blank row can no
   longer remove the litres.
   --------------------------------------------------------------------- */
USE logsheet_analysis;
GO

CREATE OR ALTER VIEW dbo.vw_diesel_hmr_monthly AS
WITH typed AS (
    SELECT  uid,
            TRY_CAST([date] AS date) AS log_date,
            shift,
            source_row,
            NULLIF(TRY_CAST(NULLIF(LTRIM(RTRIM(starting_hmr)), '') AS decimal(18,2)), 0) AS opening_hmr,
            NULLIF(TRY_CAST(NULLIF(LTRIM(RTRIM(closing_hmr)),  '') AS decimal(18,2)), 0) AS closing_hmr,
            TRY_CAST(NULLIF(LTRIM(RTRIM(diesel_issued_ltr)), '') AS decimal(18,2))       AS diesel_ltr
    FROM dbo.raw_fetched
    WHERE uid IS NOT NULL
      AND TRY_CAST([date] AS date) IS NOT NULL
),
steps AS (
    SELECT  *,
            CASE WHEN closing_hmr > opening_hmr
                 THEN closing_hmr - opening_hmr END AS hmr_step
    FROM typed
),
ranked AS (
    SELECT  *,
            ROW_NUMBER() OVER (
                PARTITION BY uid, log_date, shift, opening_hmr   -- same opening = same entry
                ORDER BY CASE WHEN hmr_step IS NOT NULL THEN 0 ELSE 1 END,
                         source_row DESC) AS rn_hmr,      -- best row for hours
            ROW_NUMBER() OVER (
                PARTITION BY uid, log_date, shift
                ORDER BY CASE WHEN diesel_ltr > 0 THEN 0 ELSE 1 END,
                         source_row DESC) AS rn_dsl       -- best row for diesel
    FROM steps
),
monthly AS (
    SELECT  uid,
            DATEFROMPARTS(YEAR(log_date), MONTH(log_date), 1)         AS month_start,
            SUM(CASE WHEN rn_hmr = 1 THEN hmr_step END)               AS total_hmr,
            SUM(CASE WHEN rn_dsl = 1 THEN ISNULL(diesel_ltr, 0) END)  AS diesel_ltr,
            COUNT(CASE WHEN rn_hmr = 1 THEN hmr_step END)             AS hmr_entries
    FROM ranked
    GROUP BY uid, DATEFROMPARTS(YEAR(log_date), MONTH(log_date), 1)
)
SELECT  uid         AS UID,
        month_start AS [Month Start],
        total_hmr   AS [Total HMR],
        diesel_ltr  AS [Diesel Issued Ltr],
        hmr_entries AS [HMR Entries],
        CASE WHEN total_hmr > 0
             THEN diesel_ltr / total_hmr END AS [Diesel Per Hour]
FROM monthly
WHERE total_hmr IS NOT NULL;
GO
