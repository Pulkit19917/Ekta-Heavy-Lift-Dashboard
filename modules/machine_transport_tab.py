"""
machine_transport_tab.py  -  the "Machine Transport" tab for the Ekta Streamlit dashboard.

WHAT IT GIVES YOU
  1. Current locations : every machine with the site it is at now, since when, and how many times it moved.
                         Machines the logsheet knows but nobody has placed yet show as NOT MAPPED.
  2. Record a transport: pick the machine (its current site is shown automatically), pick the new site,
                         the date and a reference (trailer / challan). Saved to SQL Server.
  3. Transport history : every move ever recorded. A wrong move is CANCELLED with a reason - never deleted.

HOW TO ADD IT TO YOUR DASHBOARD  (3 lines)
      from machine_transport_tab import render_machine_transport
      ... add "Machine Transport" to your st.tabs([...]) list, then:
      with tab_transport:
          render_machine_transport()

IT NEEDS the tables and views from machine_transport.sql (run that file once in SSMS).
By default it connects to localhost / logsheet_analysis with Windows login - the same as load_fetched.py.
To use another server: set the environment variable SES_SQL_SERVER (and SES_SQL_DATABASE).

The rules (validate_transfer) and the data access (SqlRepo / MemoryRepo) are separate from the screen,
so they can be tested without Streamlit or SQL Server (see test_machine_transport.py).
"""
from __future__ import annotations

import os
from datetime import date, datetime
from typing import Optional

import pandas as pd


# =============================================================================
# THE RULES  (no screen, no database - easy to test)
# =============================================================================
class TransferError(ValueError):
    """A move that is not allowed. The message is written for the person using the dashboard."""


def validate_transfer(*, uid, current_site, last_date, to_site, transfer_date,
                      today: Optional[date] = None, known_sites=None):
    today = today or date.today()
    if not uid:
        raise TransferError("Choose a machine first.")
    to_site = (to_site or "").strip()
    if not to_site:
        raise TransferError("Choose the site the machine is going to.")
    if current_site and to_site.casefold() == str(current_site).strip().casefold():
        raise TransferError(f"This machine is already at {current_site}.")
    if known_sites is not None and to_site not in known_sites:
        raise TransferError(f"'{to_site}' is not in the site list. Add the site first.")
    if transfer_date is None:
        raise TransferError("Choose the date of the transport.")
    if transfer_date > today:
        raise TransferError("The transport date cannot be in the future.")
    if last_date is not None and transfer_date <= last_date:
        raise TransferError(
            f"The date must be after the last recorded move ({last_date:%d-%b-%Y}). "
            f"If that last move is wrong, cancel it first (History section).")


# =============================================================================
# DATA ACCESS  (SQL Server for real use, memory for tests / demo)
# =============================================================================
class SqlRepo:
    """Reads and writes the tables created by machine_transport.sql."""

    def __init__(self, server: Optional[str] = None, database: Optional[str] = None):
        self.server = server or os.environ.get("SES_SQL_SERVER", "localhost")
        self.database = database or os.environ.get("SES_SQL_DATABASE", "logsheet_analysis")

    # -- connection helpers ---------------------------------------------------
    def _conn(self):
        import pyodbc
        return pyodbc.connect(
            f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={self.server};"
            f"DATABASE={self.database};Trusted_Connection=yes;", timeout=10)

    def _query(self, sql: str, params=()) -> pd.DataFrame:
        conn = self._conn()
        try:
            cur = conn.cursor()
            cur.execute(sql, *params)
            cols = [c[0] for c in cur.description]
            rows = [tuple(r) for r in cur.fetchall()]
            return pd.DataFrame.from_records(rows, columns=cols)
        finally:
            conn.close()

    # -- reading --------------------------------------------------------------
    def is_ready(self) -> bool:
        df = self._query("SELECT OBJECT_ID('dbo.machine_transfer') AS a, OBJECT_ID('dbo.vw_machine_register') AS b")
        return df.iloc[0, 0] is not None and df.iloc[0, 1] is not None and not pd.isna(df.iloc[0, 0])

    def machines(self) -> pd.DataFrame:
        return self._query(
            "SELECT uid, current_site, at_site_since, last_transfer_date, transfers, map_status "
            "FROM dbo.vw_machine_register ORDER BY uid")

    def sites(self) -> list:
        return self._query("SELECT site_name FROM dbo.ref_site WHERE is_active = 1 ORDER BY site_name")["site_name"].tolist()

    def history(self) -> pd.DataFrame:
        return self._query(
            "SELECT transfer_id, uid, from_site, to_site, transfer_date, reference, remark, source, "
            "entered_by, entered_at, is_void, void_reason "
            "FROM dbo.machine_transfer ORDER BY transfer_date DESC, transfer_id DESC")

    def last_event(self, uid: str):
        df = self._query(
            "SELECT TOP 1 transfer_id, to_site, transfer_date FROM dbo.machine_transfer "
            "WHERE uid = ? AND is_void = 0 ORDER BY transfer_date DESC, transfer_id DESC", (uid,))
        if df.empty:
            return None
        r = df.iloc[0]
        return {"id": int(r["transfer_id"]), "site": r["to_site"], "date": pd.to_datetime(r["transfer_date"]).date()}

    # -- writing --------------------------------------------------------------
    def add_site(self, name: str):
        name = (name or "").strip()
        if not name:
            raise TransferError("Type the new site name.")
        conn = self._conn()
        try:
            cur = conn.cursor()
            cur.execute("IF NOT EXISTS (SELECT 1 FROM dbo.ref_site WHERE site_name = ?) "
                        "INSERT INTO dbo.ref_site (site_name) VALUES (?)", name, name)
            conn.commit()
        finally:
            conn.close()

    def add_transfer(self, uid, to_site, transfer_date, reference="", remark="", today=None):
        conn = self._conn()
        try:
            cur = conn.cursor()
            row = cur.execute(
                "SELECT TOP 1 to_site, transfer_date FROM dbo.machine_transfer "
                "WHERE uid = ? AND is_void = 0 ORDER BY transfer_date DESC, transfer_id DESC", uid).fetchone()
            current_site, last_date = (row[0], row[1]) if row else (None, None)
            known = [r[0] for r in cur.execute("SELECT site_name FROM dbo.ref_site WHERE is_active = 1").fetchall()]
            validate_transfer(uid=uid, current_site=current_site, last_date=last_date, to_site=to_site,
                              transfer_date=transfer_date, today=today, known_sites=known)
            cur.execute(
                "INSERT INTO dbo.machine_transfer (uid, from_site, to_site, transfer_date, reference, remark, source) "
                "VALUES (?, ?, ?, ?, ?, ?, 'Dashboard')",
                uid, current_site, to_site.strip(), transfer_date, (reference or "").strip() or None,
                (remark or "").strip() or None)
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def void_last(self, uid, reason):
        reason = (reason or "").strip()
        if not reason:
            raise TransferError("Write the reason for cancelling this move.")
        ev = self.last_event(uid)
        if ev is None:
            raise TransferError("This machine has no move to cancel.")
        conn = self._conn()
        try:
            cur = conn.cursor()
            cur.execute("UPDATE dbo.machine_transfer SET is_void = 1, void_reason = ? WHERE transfer_id = ?",
                        reason, ev["id"])
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
        return ev


class MemoryRepo:
    """Same behaviour as SqlRepo, kept in memory. Used for tests and for trying the tab without SQL."""

    def __init__(self, machines=(), sites=(), events=()):
        self._machines = list(machines)
        self._sites = list(sites)
        self._events = []                     # dicts, newest id last
        self._next_id = 1
        for e in events:
            self._append(e["uid"], e.get("from_site"), e["to_site"], e["transfer_date"],
                         e.get("reference"), e.get("remark"), e.get("source", "Dashboard"))

    def _append(self, uid, from_site, to_site, transfer_date, reference, remark, source):
        self._events.append({"transfer_id": self._next_id, "uid": uid, "from_site": from_site, "to_site": to_site,
                             "transfer_date": transfer_date, "reference": reference, "remark": remark,
                             "source": source, "entered_by": "test", "entered_at": datetime.now(),
                             "is_void": False, "void_reason": None})
        self._next_id += 1

    def _live(self, uid):
        ev = [e for e in self._events if e["uid"] == uid and not e["is_void"]]
        return sorted(ev, key=lambda e: (e["transfer_date"], e["transfer_id"]))

    def is_ready(self):
        return True

    def machines(self):
        uids = sorted(set(self._machines) | {e["uid"] for e in self._events if not e["is_void"]})
        rows = []
        for u in uids:
            ev = self._live(u)
            moves = [e for e in ev if e["from_site"] is not None]
            rows.append({"uid": u,
                         "current_site": ev[-1]["to_site"] if ev else None,
                         "at_site_since": ev[-1]["transfer_date"] if ev else None,
                         "last_transfer_date": moves[-1]["transfer_date"] if moves else None,
                         "transfers": len(moves),
                         "map_status": "Mapped" if ev else "NOT MAPPED"})
        return pd.DataFrame(rows, columns=["uid", "current_site", "at_site_since", "last_transfer_date",
                                           "transfers", "map_status"])

    def sites(self):
        return sorted(self._sites)

    def history(self):
        ev = sorted(self._events, key=lambda e: (e["transfer_date"], e["transfer_id"]), reverse=True)
        return pd.DataFrame(ev)

    def last_event(self, uid):
        ev = self._live(uid)
        if not ev:
            return None
        e = ev[-1]
        return {"id": e["transfer_id"], "site": e["to_site"], "date": e["transfer_date"]}

    def add_site(self, name):
        name = (name or "").strip()
        if not name:
            raise TransferError("Type the new site name.")
        if name not in self._sites:
            self._sites.append(name)

    def add_transfer(self, uid, to_site, transfer_date, reference="", remark="", today=None):
        last = self.last_event(uid)
        validate_transfer(uid=uid, current_site=last["site"] if last else None,
                          last_date=last["date"] if last else None, to_site=to_site,
                          transfer_date=transfer_date, today=today, known_sites=self._sites)
        self._append(uid, last["site"] if last else None, to_site.strip(), transfer_date,
                     (reference or "").strip() or None, (remark or "").strip() or None, "Dashboard")

    def void_last(self, uid, reason):
        reason = (reason or "").strip()
        if not reason:
            raise TransferError("Write the reason for cancelling this move.")
        ev = self.last_event(uid)
        if ev is None:
            raise TransferError("This machine has no move to cancel.")
        for e in self._events:
            if e["transfer_id"] == ev["id"]:
                e["is_void"], e["void_reason"] = True, reason
        return ev


# =============================================================================
# THE SCREEN
# =============================================================================
def _fmt_date(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    try:
        return pd.to_datetime(v).strftime("%d-%m-%Y")
    except Exception:
        return str(v)


def _rerun(st):
    if hasattr(st, "rerun"):
        st.rerun()
    else:                                    # older Streamlit versions
        st.experimental_rerun()


def render_machine_transport(repo=None):
    import streamlit as st

    repo = repo or SqlRepo()
    st.subheader("🚚 Machine Transport")
    st.caption("Where every machine is right now, and a record of every move. When you record a transport, "
               "the machine's site changes from that date and the old site stays in the history.")

    # a message saved before the page reloaded (so it is not lost)
    msg = st.session_state.pop("transport_msg", None)
    if msg:
        st.success(msg)

    # ---- is the database ready? --------------------------------------------
    try:
        if not repo.is_ready():
            st.error("The transport tables are not in the database yet. In SSMS, open and run "
                     "machine_transport.sql once, then reload this page.")
            return
        machines = repo.machines()
        sites = repo.sites()
    except Exception as e:                    # connection problem, missing driver, etc.
        st.error(f"Could not read from SQL Server: {str(e)[:300]}")
        return

    # ---- summary cards ---------------------------------------------------------
    mapped = int((machines["map_status"] == "Mapped").sum()) if not machines.empty else 0
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Machines", len(machines))
    c2.metric("Mapped to a site", mapped)
    c3.metric("Not mapped", len(machines) - mapped)
    c4.metric("Sites", len(sites))

    t_now, t_record, t_hist = st.tabs(["📍 Current locations", "➕ Record a transport", "🕘 Transport history"])

    # ============================== 1. CURRENT LOCATIONS ==========================
    with t_now:
        f1, f2, f3 = st.columns([2, 2, 1])
        chosen_sites = f1.multiselect("Site", sorted(machines["current_site"].dropna().unique().tolist()),
                                      placeholder="All sites")
        search = f2.text_input("Search machine / UID", "")
        only_unmapped = f3.checkbox("Only NOT MAPPED")

        view = machines.copy()
        if chosen_sites:
            view = view[view["current_site"].isin(chosen_sites)]
        if search.strip():
            view = view[view["uid"].str.contains(search.strip(), case=False, na=False)]
        if only_unmapped:
            view = view[view["map_status"] == "NOT MAPPED"]

        show = view.rename(columns={
            "uid": "Machine (UID)", "current_site": "Current site", "at_site_since": "At this site since",
            "last_transfer_date": "Last move", "transfers": "Moves", "map_status": "Status"}).copy()
        for col in ("At this site since", "Last move"):
            show[col] = show[col].map(_fmt_date)
        st.caption(f"Showing {len(show)} machine(s)")
        st.dataframe(show, hide_index=True)
        st.download_button("Download this table (CSV)", show.to_csv(index=False).encode("utf-8"),
                           file_name="machine_locations.csv", mime="text/csv")

        per_site = machines.dropna(subset=["current_site"]).groupby("current_site").size()
        if not per_site.empty:
            st.markdown("**Machines per site**")
            st.bar_chart(per_site)

    # ============================== 2. RECORD A TRANSPORT =========================
    with t_record:
        if machines.empty:
            st.info("No machines found yet. Load the logsheet data first.")
        else:
            labels = machines["uid"].tolist()
            uid = st.selectbox("Machine", labels, index=None, placeholder="Type to search a machine...")
            current = None
            if uid:
                row = machines[machines["uid"] == uid].iloc[0]
                current = row["current_site"] if isinstance(row["current_site"], str) else None
                if current:
                    st.info(f"📍 Now at **{current}** (since {_fmt_date(row['at_site_since'])}).")
                else:
                    st.warning("This machine is NOT MAPPED yet. Record its site below (first placement).")

            options = [s for s in sites if s != current]
            with st.form("transport_form", clear_on_submit=True):
                to_site = st.selectbox("Going to site" if current else "Site", options, index=None,
                                       placeholder="Choose the site...")
                when = st.date_input("Date of transport", value=date.today(), max_value=date.today(),
                                     format="DD/MM/YYYY")
                ref = st.text_input("Reference (trailer / vehicle / challan no.)", "")
                remark = st.text_area("Remark (optional)", "", height=70)
                go = st.form_submit_button("Save transport")
            if go:
                saved = False
                try:
                    repo.add_transfer(uid, to_site, when, ref, remark)
                    st.session_state["transport_msg"] = (
                        f"Saved: {uid} → {to_site} on {when:%d-%m-%Y}."
                        if current else f"Saved: {uid} placed at {to_site} from {when:%d-%m-%Y}.")
                    saved = True
                except TransferError as e:
                    st.error(str(e))
                except Exception as e:
                    st.error(f"Could not save: {str(e)[:300]}")
                if saved:
                    _rerun(st)          # outside the try, so the reload is never mistaken for an error

            with st.expander("➕ A site is missing from the list? Add it"):
                new_site = st.text_input("New site name", "", key="new_site_name")
                if st.button("Add site"):
                    added = False
                    try:
                        repo.add_site(new_site)
                        st.session_state["transport_msg"] = f"Site added: {new_site.strip()}"
                        added = True
                    except TransferError as e:
                        st.error(str(e))
                    except Exception as e:
                        st.error(f"Could not add the site: {str(e)[:300]}")
                    if added:
                        _rerun(st)

    # ============================== 3. HISTORY ====================================
    with t_hist:
        hist = repo.history()
        if hist.empty:
            st.info("No moves recorded yet.")
        else:
            h1, h2, h3 = st.columns([2, 2, 1])
            h_uid = h1.text_input("Machine / UID contains", "", key="hist_uid")
            h_site = h2.text_input("Site contains (from or to)", "", key="hist_site")
            incl_void = h3.checkbox("Show cancelled", key="hist_void")

            hv = hist.copy()
            if not incl_void:
                hv = hv[~hv["is_void"].astype(bool)]
            if h_uid.strip():
                hv = hv[hv["uid"].str.contains(h_uid.strip(), case=False, na=False)]
            if h_site.strip():
                m = (hv["from_site"].fillna("").str.contains(h_site.strip(), case=False)
                     | hv["to_site"].fillna("").str.contains(h_site.strip(), case=False))
                hv = hv[m]

            out = hv[["transfer_date", "uid", "from_site", "to_site", "reference", "remark", "source",
                      "entered_by", "is_void", "void_reason"]].rename(columns={
                "transfer_date": "Date", "uid": "Machine (UID)", "from_site": "From", "to_site": "To",
                "reference": "Reference", "remark": "Remark", "source": "Source", "entered_by": "Entered by",
                "is_void": "Cancelled", "void_reason": "Cancel reason"}).copy()
            out["Date"] = out["Date"].map(_fmt_date)
            st.caption(f"Showing {len(out)} move(s)")
            st.dataframe(out, hide_index=True)
            st.download_button("Download history (CSV)", out.to_csv(index=False).encode("utf-8"),
                               file_name="machine_transport_history.csv", mime="text/csv")

        with st.expander("↩️ Cancel a machine's last move (it was entered wrongly)"):
            st.caption("The move is not deleted: it is marked cancelled with your reason, and the machine goes "
                       "back to its previous site.")
            c_uid = st.selectbox("Machine", machines["uid"].tolist() if not machines.empty else [],
                                 index=None, placeholder="Choose a machine...", key="cancel_uid")
            if c_uid:
                ev = repo.last_event(c_uid)
                if ev:
                    st.write(f"Last move: arrived at **{ev['site']}** on {ev['date']:%d-%m-%Y}")
                else:
                    st.write("This machine has no recorded move.")
            reason = st.text_input("Reason for cancelling", "", key="cancel_reason")
            sure = st.checkbox("Yes, cancel this move", key="cancel_sure")
            if st.button("Cancel last move"):
                cancelled = False
                try:
                    if not c_uid:
                        raise TransferError("Choose a machine first.")
                    if not sure:
                        raise TransferError("Tick the box to confirm.")
                    ev = repo.void_last(c_uid, reason)
                    st.session_state["transport_msg"] = f"Cancelled: {c_uid} arrival at {ev['site']} on {ev['date']:%d-%m-%Y}."
                    cancelled = True
                except TransferError as e:
                    st.error(str(e))
                except Exception as e:
                    st.error(f"Could not cancel: {str(e)[:300]}")
                if cancelled:
                    _rerun(st)
