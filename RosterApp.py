import sys
import io
import copy
import os
import tempfile
from datetime import datetime

import pandas as pd
import requests
import streamlit as st

sys.path.insert(0, os.path.dirname(__file__))
from RosterScheduler_Combined import (
    build_scheduler,
    ROSTER_CONFIGS,
    get_singapore_ph,
    fetch_singapore_ph,
    _parse_date,
)

st.set_page_config(page_title="Roster Scheduler", layout="wide")
st.title("Roster Scheduler")

TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), "templates")


def find_template(roster_type):
    """Path to the committed Excel template for this roster type, or None."""
    for ext in ("xlsx", "xlsm"):
        path = os.path.join(TEMPLATE_DIR, f"Templates_{roster_type}.{ext}")
        if os.path.exists(path):
            return path
    return None

# ── Google Sheets ─────────────────────────────────────────────────────────────

def sheet_config(roster_type):
    """{spreadsheet_id, tabs: {name: gid}} for this roster, from st.secrets."""
    try:
        return dict(st.secrets["sheets"][roster_type])
    except Exception:
        return {}


def fetch_sheet_csv(spreadsheet_id, gid):
    url = (f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}"
           f"/export?format=csv&gid={gid}")
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    # A sheet that isn't link-viewable returns a sign-in page with status 200.
    if resp.content.lstrip()[:1] == b"<":
        raise ValueError("Sheet is not publicly viewable — Google returned a login page.")
    return resp.content


def preview_data(csv_bytes, roster_type):
    """Mirror what load_data does, so the preview matches what the solver sees."""
    cfg = ROSTER_CONFIGS[roster_type]
    df  = pd.read_csv(io.BytesIO(csv_bytes), header=1)
    df.columns = [str(c).strip() for c in df.columns]

    staff = df
    if "Name" in df.columns:
        staff = df[df["Name"].notna() & (df["Name"].astype(str).str.strip() != "")]

    missing = [c for c in cfg["required_cols"] if c not in df.columns]
    # Same rule the scheduler uses: date columns are those past the metadata
    # columns whose header parses as a date. Anything else it warns about and skips.
    dates = [c for c in df.columns[cfg["date_col_start"]:] if _parse_date(c)]
    return staff, missing, dates

# ── Session state ─────────────────────────────────────────────────────────────

for _k, _v in [("result_xlsx_bytes", None), ("result_xlsx_name", None),
               ("result_csv_bytes", None),  ("result_csv_name", None),
               ("solve_log", None), ("error", None),
               ("csv_bytes", None), ("csv_source", None),
               ("csv_roster", None)]:
    if _k not in st.session_state:
        st.session_state[_k] = _v


def stage_csv(data, source, roster_type):
    """Hold the loaded staff data for the other tabs to use."""
    st.session_state.csv_bytes  = data
    st.session_state.csv_source = source
    st.session_state.csv_roster = roster_type

def strip_progress(log):
    """Drop the solver's per-solution progress lines, e.g. '  [12.3s] solution obj=4180'."""
    keep = [ln for ln in log.splitlines() if not ln.lstrip().startswith("[")]
    return "\n".join(keep).strip()


def fmt_date(dt):
    return f"{dt.day} {dt:%b %Y}"

# ── Tabs ──────────────────────────────────────────────────────────────────────

tab_import, tab_ph, tab_cfg, tab_run = st.tabs(
    ["1 · Import data", "2 · Public Holidays", "3 · Config", "4 · Run"]
)

# ── 1 · Import data ───────────────────────────────────────────────────────────

with tab_import:
    roster_type = st.radio("Roster type", ["HO", "MO", "REG"], horizontal=True)

    # Switching roster type invalidates whatever was loaded for the previous one.
    if st.session_state.csv_roster not in (None, roster_type):
        stage_csv(None, None, None)

    st.subheader("Staff data")
    sheet = sheet_config(roster_type)
    tabs  = dict(sheet.get("tabs", {}))

    if tabs:
        cols = st.columns([2, 1], vertical_alignment="bottom")
        tab_name = cols[0].selectbox("Month tab", list(tabs))
        if cols[1].button("Pull from Google Sheet", type="primary",
                          width="stretch"):
            try:
                with st.spinner("Pulling…"):
                    data = fetch_sheet_csv(sheet["spreadsheet_id"], tabs[tab_name])
                stage_csv(data, f"{roster_type} sheet — {tab_name}", roster_type)
            except Exception as exc:
                st.error(f"Pull failed: {exc}")
    else:
        st.caption(f"No sheet configured for {roster_type} in secrets.")

    csv_file = st.file_uploader("Or upload a CSV", type="csv")
    if csv_file is not None and csv_file.getvalue() != st.session_state.csv_bytes:
        stage_csv(csv_file.getvalue(), f"Upload — {csv_file.name}", roster_type)

    st.subheader("Previous month excel")
    prev_file = st.file_uploader(
        "Optional, to import recent calls and points", type=["xlsx", "xlsm"],
        help="Carries cumulative call points and months forward. Optional.",
    )

    st.subheader("Template")
    tpl_path = find_template(roster_type)
    if tpl_path:
        st.caption(f"`templates/{os.path.basename(tpl_path)}`")
    else:
        st.warning(
            f"No `templates/Templates_{roster_type}.xlsx` in the repo — "
            "output will be CSV only."
        )

    st.divider()
    st.subheader("Check data")

    span = None   # (first, last) datetimes of the imported month

    if st.session_state.csv_bytes is None:
        st.info("Pull from the Google Sheet, or upload a CSV, above.")
    else:
        try:
            staff, missing, dates = preview_data(st.session_state.csv_bytes, roster_type)
        except Exception as exc:
            st.error(f"Could not read that data: {exc}")
        else:
            parsed = [_parse_date(d) for d in dates]
            if parsed:
                span = (parsed[0], parsed[-1])

            st.caption(st.session_state.csv_source)
            m = st.columns(2)
            m[0].metric("Staff", len(staff))
            m[1].metric("Dates", f"{fmt_date(span[0])} – {fmt_date(span[1])}" if span else "—")

            if missing:
                st.error(f"Missing required columns for {roster_type}: {', '.join(missing)}")
            if not dates:
                st.error("No date columns found — is this the right tab and roster type?")
            st.dataframe(staff.head(10), width="stretch")


# ── 2 · Public Holidays ───────────────────────────────────────────────────────

with tab_ph:
    st.subheader("Singapore Public Holidays")
    st.text("Please check the dates for the pertinent months. In particular, off-in-lieus may not be included.")

    year = span[0].year if span else datetime.today().year
    st.caption(f"Year {year}, taken from the imported dates."
               if span else f"No data imported yet — showing {year}.")

    ph_key = f"ph_text_{year}"
    if ph_key not in st.session_state:
        try:
            st.session_state[ph_key] = "\n".join(get_singapore_ph(year))
        except ValueError:
            st.session_state[ph_key] = ""
            st.warning(f"No hardcoded holidays for {year}. "
                       "Add the year to `_SG_PUBLIC_HOLIDAYS` in the scheduler.")

    if st.button("Fetch from data.gov.sg"):
        fetched = fetch_singapore_ph(year)
        if fetched:
            st.session_state[ph_key] = "\n".join(fetched)
            st.success(f"Fetched {len(fetched)} holidays")
        else:
            st.error("Fetch failed — keeping current list")

    ph_text = st.text_area(
        "Public holidays — one per line (D-Mon-YY). Edit to add or remove.",
        height=320,
        key=ph_key,
    )

    final_phs = [h.strip() for h in ph_text.splitlines() if h.strip()]

# ── Config ────────────────────────────────────────────────────────────────────

with tab_cfg:
    cfg = copy.deepcopy(ROSTER_CONFIGS[roster_type])
    sc  = cfg["shift_categories"]

    _CAT_LABELS = {
        "main":          "Main shifts",
        "half":          "Half call",
        "weekend_extra": "Extra weekend shifts",
        "cicu":          "CICU",
        "hybrid_shift":  "Hybrid shift (half-call weekdays, full call weekends)",
        "wr":            "Weekend Round",
        "sb":            "SB"
    }
    _DAY_LABELS = {
        "weekday": "Weekday", "saturday": "Saturday",
        "sunday":  "Sunday",  "ph":       "PH",
    }
    _DAY_TYPES  = ["weekday", "saturday", "sunday", "ph"]
    _CAT_ORDER  = ["main", "weekend_extra", "cicu", "hybrid_shift", "wr", "sb", "half"]

    # ── Shift Categories ──────────────────────────────────────────────────────
    st.caption("Leave as is to keep the default settings")
    st.subheader("Shift Categories")
    st.caption(
        "Edit shift names as comma-separated values. "
        "Clear a field to disable that category. "
    )

    for cat in _CAT_ORDER:
        names_str = st.text_input(
            _CAT_LABELS[cat],
            value=", ".join(sc.get(cat, {}).get("names", [])),
            key=f"sc_names_{roster_type}_{cat}",
        )
        sc.setdefault(cat, {})["names"] = [
            n.strip().upper() for n in names_str.split(",") if n.strip()
        ]

    st.divider()

    # ── Slot Counts ───────────────────────────────────────────────────────────
    st.subheader("Slot Counts per Day")
    st.caption("Slots to fill per day type for WR, SB, and half-call shifts. Main, CICU, weekend extra, and hybrid shifts always fill once each day.")

    slot_cats = [c for c in ("wr", "sb", "half") if sc.get(c, {}).get("names")]

    if slot_cats:
        hdr_cols = st.columns([2] + [1] * len(slot_cats))
        hdr_cols[0].markdown("**Day type**")
        for i, cat in enumerate(slot_cats):
            hdr_cols[i + 1].markdown(f"**{_CAT_LABELS[cat]}**")

        for dt in _DAY_TYPES:
            row_cols = st.columns([2] + [1] * len(slot_cats))
            row_cols[0].markdown(_DAY_LABELS[dt])
            for i, cat in enumerate(slot_cats):
                slots = sc[cat].setdefault("slots", {})
                slots[dt] = row_cols[i + 1].number_input(
                    label=f"{dt}_{cat}",
                    label_visibility="collapsed",
                    min_value=0, max_value=20,
                    value=int(slots.get(dt, 0)),
                    key=f"sc_slots_{roster_type}_{dt}_{cat}",
                )

        if sc.get("wr", {}).get("names"):
            sc["wr"]["ph_after_sunday"] = st.number_input(
                "Special case: WR slots on a PH following a Sunday",
                min_value=0, max_value=10,
                value=int(sc["wr"].get("ph_after_sunday", 0)),
                key=f"sc_wr_phas_{roster_type}",
            )
    else:
        st.caption("No slot-based shifts defined — add names above to configure slots.")

    st.divider()

    # ── Call Points ───────────────────────────────────────────────────────────
    st.subheader("Call Points")
    scale = cfg.get("call_points_scale", 1)
    if scale > 1:
        st.caption(f"Stored ×{scale} for integer arithmetic for code — actual call points = stored ÷ {scale}.")

    cp      = cfg["call_points"]
    cp_cols = st.columns(len(cp))
    for i, (day, pts) in enumerate(cp.items()):
        cp[day] = cp_cols[i].number_input(
            day, min_value=0, max_value=50, value=int(pts),
            key=f"cp_{roster_type}_{day}",
        )

    if "r3_points" in cfg:
        st.markdown("**Hybrid shift points** — half-call on weekdays, full call on weekends")
        r3p      = cfg["r3_points"]
        r3p_cols = st.columns(len(r3p))
        for i, (day, pts) in enumerate(r3p.items()):
            r3p[day] = r3p_cols[i].number_input(
                day, min_value=0, max_value=50, value=int(pts),
                key=f"r3p_{roster_type}_{day}",
            )

    if "ho6_points" in cfg:
        cfg["ho6_points"] = st.number_input(
            "Half call points (HO6)",
            min_value=0, max_value=20, value=int(cfg["ho6_points"]),
            key=f"ho6pts_{roster_type}",
        )

    st.divider()

    # ── Limits ────────────────────────────────────────────────────────────────
    st.subheader("Limits")
    _LIM_HINTS = {
        "wr_max":      "Maximum WR shifts per person",
        "sb_max":      "Maximum SB shifts per person",
        "rp_r3_min":   "Minimum R3 shifts for RPs (Mon–Thu only)",
        "rp_r3_max":   "Maximum R3 shifts for RPs (Mon–Thu only)",
        "rp_wr_max":   "Maximum weekend WR rounds for RPs (hard cap)",
        "rp_wr_target":"Weekend WR rounds each RP should get (soft — see wr_target weight)",
        "ac_callpoints_min": "Minimum total call points for ACs (stored ×2, so 2 = 1.0)",
        "ac_callpoints_max": "Maximum total call points for ACs (stored ×2, so 3 = 1.5)",
        "ho4_max_pct": "Max % of an HO's HO1–HO5 calls that can be HO4 (hard rule, beats team prefs). 100 disables",
    }
    lim      = cfg["limits"]
    lim_cols = st.columns(min(len(lim), 4))
    for i, (k, v) in enumerate(lim.items()):
        with lim_cols[i % len(lim_cols)]:
            lim[k] = st.number_input(
                k, min_value=0, max_value=100, value=int(v),
                help=_LIM_HINTS.get(k),
                key=f"lim_{roster_type}_{k}",
            )

    st.divider()

    # ── Soft Penalty Weights ──────────────────────────────────────────────────
    st.subheader("Soft Penalty Weights")
    pen      = cfg["soft_penalties"]
    has_team = bool(cfg.get("team_preferences"))
    pen_cols = st.columns(len(pen) + (1 if has_team else 0))
    for i, (k, v) in enumerate(pen.items()):
        pen[k] = pen_cols[i].number_input(
            k, min_value=0, max_value=500, value=int(v),
            key=f"pen_{roster_type}_{k}",
        )
    if has_team:
        cfg["team_pref_penalty"] = pen_cols[len(pen)].number_input(
            "Team pref", min_value=0, max_value=500,
            value=int(cfg.get("team_pref_penalty", 2)),
            help="Penalty per shift assigned outside a staff member's preferred team shift",
            key=f"team_pref_{roster_type}",
        )

    st.divider()

    # ── Fairness Weights ──────────────────────────────────────────────────────
    _METRIC_HINTS = {
        "pts":           "Total call points",
        "full_calls":    "Number of calls",
        "sat_calls":     "Number of Saturday calls",
        "wr_count":      "Number of WR shifts",
        "wr_target":     "Penalty per weekend round an RP falls short of rp_wr_target. 0 disables",
        "sb_count":      "Number of SB shifts",
        "ho6_count":     "Number of HO6 shifts — evens them out across HOs",
        "golden_wknds":  "Fri–Sat–Sun triplets completely free",
        "shift_spacing": "Spreads a person's calls apart: cost for 3-day gap 4, 5-day 2, "
                         "6-day 1, 7+ free. 0 disables",
        "cross_month":   "Deviation from running call-point average across months",
    }
    st.subheader("Fairness Weights")
    for pool in cfg["fairness_pools"]:
        st.markdown(f"**{pool['label']}**")
        metric_keys = list(pool["metrics"].items())
        m_cols      = st.columns(min(len(metric_keys), 4))
        for i, (k, default) in enumerate(metric_keys):
            with m_cols[i % len(m_cols)]:
                pool["metrics"][k] = st.number_input(
                    k, min_value=0, max_value=200, value=int(default),
                    help=_METRIC_HINTS.get(k),
                    key=f"m_{roster_type}_{pool['label']}_{k}",
                )

    st.divider()

    # ── Solver ────────────────────────────────────────────────────────────────
    st.subheader("Solver")
    time_limit = st.slider("Time limit (seconds)", 30, 600, 300, step=30)

# ── Run ───────────────────────────────────────────────────────────────────────

with tab_run:
    st.subheader("Generate Roster")

    ready = st.session_state.csv_bytes is not None
    if not ready:
        st.info("Import staff data on the Import data tab first.")

    if st.button("Generate Roster", disabled=not ready, type="primary"):
        st.session_state.result_xlsx_bytes = None
        st.session_state.result_xlsx_name  = None
        st.session_state.result_csv_bytes  = None
        st.session_state.result_csv_name   = None
        st.session_state.solve_log         = None
        st.session_state.error             = None

        log_buf    = io.StringIO()
        old_stdout = sys.stdout

        try:
            with st.spinner("Solving… this may take a few minutes"):
                with tempfile.TemporaryDirectory() as tmpdir:

                    csv_path = os.path.join(tmpdir, "input.csv")
                    with open(csv_path, "wb") as f:
                        f.write(st.session_state.csv_bytes)

                    prev_path = None
                    if prev_file and tpl_path:
                        prev_path = os.path.join(tmpdir, "prev.xlsx")
                        with open(prev_path, "wb") as f:
                            f.write(prev_file.getvalue())

                    sys.stdout = log_buf
                    try:
                        scheduler = build_scheduler(
                            roster_type, csv_path, tmpdir,
                            copy.deepcopy(cfg), tpl_path, prev_path,
                        )
                        scheduler.set_public_holidays(final_phs)
                        scheduler.set_base_year(year)
                        scheduler.load_data()
                        df = scheduler.solve_and_export(
                            time_limit=float(time_limit),
                        )
                    finally:
                        sys.stdout = old_stdout

                    st.session_state.solve_log = log_buf.getvalue()

                    if df is None:
                        st.session_state.error = (
                            "Solver found no solution. "
                            "Check the log — likely infeasible constraints or too few staff."
                        )
                    else:
                        skip = {"prev.xlsx", "input.csv"}

                        for fname in sorted(os.listdir(tmpdir)):
                            if fname in skip:
                                continue
                            fpath = os.path.join(tmpdir, fname)
                            with open(fpath, "rb") as f:
                                data = f.read()
                            if fname.endswith(".xlsx"):
                                st.session_state.result_xlsx_bytes = data
                                st.session_state.result_xlsx_name  = fname
                            elif fname.endswith(".csv"):
                                st.session_state.result_csv_bytes = data
                                st.session_state.result_csv_name  = fname

        except Exception as exc:
            sys.stdout = old_stdout
            st.session_state.error     = str(exc)
            st.session_state.solve_log = log_buf.getvalue()

    # ── Output ────────────────────────────────────────────────────────────────

    if st.session_state.error:
        st.error(st.session_state.error)

    if st.session_state.result_xlsx_bytes or st.session_state.result_csv_bytes:
        st.success("Roster generated.")
        dl_cols = st.columns(2)
        if st.session_state.result_xlsx_bytes:
            dl_cols[0].download_button(
                label="⬇ Download Excel",
                data=st.session_state.result_xlsx_bytes,
                file_name=st.session_state.result_xlsx_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        if st.session_state.result_csv_bytes:
            dl_cols[1].download_button(
                label="⬇ Download CSV",
                data=st.session_state.result_csv_bytes,
                file_name=st.session_state.result_csv_name,
                mime="text/csv",
            )

    if st.session_state.solve_log:
        st.subheader("Summary")
        st.text(strip_progress(st.session_state.solve_log))
        with st.expander("Full solver log"):
            st.text(st.session_state.solve_log)
