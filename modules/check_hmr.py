"""
create_coverage_views.py  -  STEP 3 (part 2): make MISSING data visible

Problem: a plain table only contains the rows that exist. A machine that was
never entered on a given day simply has no row, so it silently disappears
from every total. This script builds the list of shifts we EXPECT and matches
what we actually have against it, so missing data becomes a number we can
report, not a hole.

Creates two views (run create_views.py first, they build on logsheet_metrics):

  shift_status      one row per machine x date x shift that SHOULD exist
                    (date from START_DATE up to yesterday), with entry_status:
        ok             hours_run is known and sensible
        no_entry       no row at all for that shift
        closing_blank  row exists but the closing HMR is empty
        zero_entered   closing HMR was typed as 0 (idle OR not entered - undecided)
        start_unknown  closing HMR exists but no starting HMR could be found
        invalid        hours_run negative or above the limit (probable typo)

  machine_coverage  one row per machine: coverage %, status counts, hours
                    reported from good shifts, and span_hours - the change in
                    the HMR meter between the first and last good reading.
                    gap_hours = span_hours - reported_hours = machine hours
                    that happened in shifts with missing data (the meter is
                    cumulative, so those hours are not lost, only unassigned).

USAGE: python create_coverage_views.py     (safe to run again any time)
"""

import sqlite3

# ============================== CONFIG ==============================
import config   # folders are set in config.py

DB_FILE = str(config.ANALYSIS_DB)
START_DATE = "2026-09-01"     # first day of the analysis window
# ======================================================================

SHIFT_STATUS_SQL = f"""
CREATE VIEW shift_status AS
WITH RECURSIVE cal(d) AS (
    -- a calendar: every date from START_DATE up to yesterday
    SELECT '{START_DATE}'
    UNION ALL
    SELECT date(d, '+1 day') FROM cal
    WHERE d < date('now', 'localtime', '-1 day')
),
combos AS (
    -- every machine + shift pattern seen in the data
    SELECT DISTINCT source_file_name, uid, shift
    FROM logsheet
    WHERE uid <> ''
)
SELECT c.source_file_name, c.uid, c.shift, cal.d AS date,
       m.starting_hmr_used, m.closing_hmr, m.hours_run, m.start_source, m.dq_flags,
       CASE
           WHEN m.date IS NULL                                   THEN 'no_entry'
           WHEN m.closing_hmr IS NULL
                AND m.dq_flags LIKE '%ZERO_AS_BLANK:closing_hmr%' THEN 'zero_entered'
           WHEN m.closing_hmr IS NULL                            THEN 'closing_blank'
           WHEN m.starting_hmr_used IS NULL                      THEN 'start_unknown'
           WHEN m.hours_valid = 0                                THEN 'invalid'
           ELSE 'ok'
       END AS entry_status
FROM combos c
CROSS JOIN cal
LEFT JOIN logsheet_metrics m
       ON m.source_file_name = c.source_file_name
      AND m.uid   = c.uid
      AND m.shift = c.shift
      AND m.date  = cal.d
"""

MACHINE_COVERAGE_SQL = """
CREATE VIEW machine_coverage AS
SELECT *, ROUND(span_hours - reported_hours, 1) AS gap_hours
FROM (
    SELECT source_file_name, uid,
           COUNT(*)                                   AS expected_shifts,
           SUM(entry_status = 'ok')                   AS ok_shifts,
           SUM(entry_status = 'no_entry')             AS no_entry,
           SUM(entry_status = 'closing_blank')        AS closing_blank,
           SUM(entry_status = 'zero_entered')         AS zero_entered,
           SUM(entry_status = 'start_unknown')        AS start_unknown,
           SUM(entry_status = 'invalid')              AS invalid,
           ROUND(100.0 * SUM(entry_status = 'ok') / COUNT(*), 1) AS coverage_pct,
           ROUND(SUM(CASE WHEN entry_status = 'ok' THEN hours_run END), 1) AS reported_hours,
           ROUND(MAX(CASE WHEN entry_status = 'ok' THEN closing_hmr END)
               - MIN(CASE WHEN entry_status = 'ok' THEN starting_hmr_used END), 1) AS span_hours
    FROM shift_status
    GROUP BY source_file_name, uid
)
"""


def show(con, title, sql):
    cur = con.execute(sql)
    cols = [d[0] for d in cur.description]
    rows = cur.fetchall()
    print(f"\n{title}")
    print("  " + " | ".join(cols))
    for r in rows:
        print("  " + " | ".join("" if v is None else str(v) for v in r))


def main():
    con = sqlite3.connect(DB_FILE)
    try:
        have = con.execute(
            "SELECT name FROM sqlite_master WHERE type='view' AND name='logsheet_metrics'").fetchone()
        if not have:
            print("ERROR: view 'logsheet_metrics' not found. Run create_views.py first.")
            return

        for name in ("machine_coverage", "shift_status"):
            con.execute(f"DROP VIEW IF EXISTS {name}")
        con.execute(SHIFT_STATUS_SQL)
        con.execute(MACHINE_COVERAGE_SQL)
        con.commit()
        print("Views 'shift_status' and 'machine_coverage' created.")

        show(con, "1) Overall: what happened to the expected shifts?", """
            SELECT entry_status,
                   COUNT(*) AS shifts,
                   ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM shift_status), 1) AS pct
            FROM shift_status
            GROUP BY entry_status
            ORDER BY shifts DESC""")

        show(con, "2) Coverage by site (lowest first)", """
            SELECT source_file_name,
                   SUM(expected_shifts) AS expected,
                   SUM(ok_shifts)       AS ok,
                   ROUND(100.0 * SUM(ok_shifts) / SUM(expected_shifts), 1) AS coverage_pct
            FROM machine_coverage
            GROUP BY source_file_name
            ORDER BY coverage_pct""")

        show(con, "3) 10 machines with the lowest coverage", """
            SELECT source_file_name, uid, expected_shifts, ok_shifts, coverage_pct,
                   no_entry, closing_blank, zero_entered,
                   reported_hours, span_hours, gap_hours
            FROM machine_coverage
            ORDER BY coverage_pct
            LIMIT 10""")

        show(con, "4) Missing entries in the last 3 days, by site (feedback list)", """
            SELECT source_file_name, COUNT(*) AS missing_shifts
            FROM shift_status
            WHERE entry_status IN ('no_entry', 'closing_blank', 'zero_entered')
              AND date >= date('now', 'localtime', '-3 days')
            GROUP BY source_file_name
            ORDER BY missing_shifts DESC""")
    finally:
        con.close()


if __name__ == "__main__":
    main()