import argparse
import json
import os
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


# Default Urgency -> (Priority SLA, SLA HH:MM:SS, SLA Hours)
DEFAULT_URGENCY_MAP = {
    "total loss of service": ("P1", "01:00:00", 1.0),
    "severe disruption": ("P2", "04:00:00", 4.0),
    "slight disruption": ("P3", "48:00:00", 48.0),
    "no disruption": ("P4", "48:00:00", 48.0),
}

BASE_DIR = Path(__file__).resolve().parent


def _clean_str(val) -> str:
    """Normalize cell values to clean strings while preserving intentional #N/A or 0 markers."""
    if pd.isna(val):
        return ""
    s = str(val).replace("\xa0", " ").strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _is_missing_lookup(val) -> bool:
    """Return True if a primary VLOOKUP result is blank, #N/A, or 0."""
    s = _clean_str(val).upper()
    return s in ("", "#N/A", "NAN", "NONE", "0")


def _compute_aging_bucket(created_ts: pd.Timestamp, as_on_dt: pd.Timestamp) -> str:
    """Compute Aging bucket matching Excel formula: < 7 Days, 7-30 Days, 30-180, >180 Days."""
    if pd.isna(created_ts):
        return ""
    # Excel's TODAY() - Creation_Time compares date/serial difference in days
    days = (as_on_dt.normalize() - created_ts.normalize()).days
    if days < 7:
        return "< 7 Days"
    elif days <= 30:
        return "7-30 Days"
    elif days <= 180:
        return "30-180"
    else:
        return ">180 Days"


def _format_timedelta_hms(td: pd.Timedelta) -> str:
    """Format a Timedelta as total HH:MM:SS (even when > 24 hours)."""
    if pd.isna(td):
        return ""
    total_sec = max(0, int(round(td.total_seconds())))
    hours, rem = divmod(total_sec, 3600)
    minutes, seconds = divmod(rem, 60)
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"


def _read_sheet_flexible(filepath: str, preferred_sheets: list) -> pd.DataFrame:
    """Read the first matching sheet name from an Excel file, or fallback to sheet 0."""
    xls = pd.ExcelFile(filepath)
    for name in preferred_sheets:
        if name in xls.sheet_names:
            return pd.read_excel(filepath, sheet_name=name)
    return pd.read_excel(filepath, sheet_name=xls.sheet_names[0])


def sync_lookup_cache(
    workspace_dir: Path,
    updated_owners_file: Optional[str] = None,
    pending_inc_file: Optional[str] = None,
    pen_bob_file: Optional[str] = None,
    log_callback: Callable[[str], None] = print,
) -> Dict:
    """
    Manage paths.json and sla_breached_cache.json inside workspace_dir.
    Re-parses Excel lookup sheets ONLY when a new file path is supplied or the file's mtime changed.
    """
    workspace_dir.mkdir(parents=True, exist_ok=True)
    paths_file = workspace_dir / "paths.json"
    cache_file = workspace_dir / "sla_breached_cache.json"

    paths_data = {
        "updated_owners_file": "",
        "pending_inc_file": "",
        "pen_bob_file": "",
        "mtimes": {},
    }
    if paths_file.exists():
        with open(paths_file, "r", encoding="utf-8") as f:
            paths_data.update(json.load(f))

    cache_data = {
        "group_owners": {},   # Service desk group Name -> owner metadata
        "pending_inc_id": {}, # Id -> fallback owner metadata
        "pen_bob_id": {},     # Id -> BOB SOC metadata
    }
    if cache_file.exists():
        with open(cache_file, "r", encoding="utf-8") as f:
            cache_data.update(json.load(f))

    # Override paths if explicitly provided
    if updated_owners_file:
        paths_data["updated_owners_file"] = str(Path(updated_owners_file).resolve())
    if pending_inc_file:
        paths_data["pending_inc_file"] = str(Path(pending_inc_file).resolve())
    if pen_bob_file:
        paths_data["pen_bob_file"] = str(Path(pen_bob_file).resolve())

    cache_dirty = False
    mtimes = paths_data.setdefault("mtimes", {})

    # 1. Updated Owners (Service desk group Name -> IT/NON-IT, Bank Owners, Escalation, DGM, Category)
    upd_path = paths_data.get("updated_owners_file", "")
    if upd_path and os.path.exists(upd_path):
        curr_mtime = os.path.getmtime(upd_path)
        if mtimes.get("updated_owners_file") != curr_mtime or not cache_data["group_owners"]:
            log_callback(f"[Cache] Parsing Updated Owners file: {upd_path}")
            df_upd = _read_sheet_flexible(upd_path, ["Updated Incident(23-09)", "Details"])
            df_upd.columns = [str(c).strip() for c in df_upd.columns]

            # Handle slight column header variations gracefully
            col_it = "IT /NON-IT" if "IT /NON-IT" in df_upd.columns else "IT/NON-IT"
            col_owner = "Bank Owners (CM)" if "Bank Owners (CM)" in df_upd.columns else "Bank Owners"
            col_esc = "Escalation  (AGM)" if "Escalation  (AGM)" in df_upd.columns else "Escalation"
            col_dgm = "DGM"
            col_cat = "Category" if "Category" in df_upd.columns else "Verticals"

            group_map = {}
            for _, row in df_upd.iterrows():
                grp = _clean_str(row.get("Service desk group Name", ""))
                if not grp:
                    continue
                group_map[grp.lower()] = {
                    "IT/NON-IT": _clean_str(row.get(col_it, "")),
                    "Bank Owners": _clean_str(row.get(col_owner, "")),
                    "Escalation ": _clean_str(row.get(col_esc, "")),
                    "DGM": _clean_str(row.get(col_dgm, "")),
                    "Category": _clean_str(row.get(col_cat, "")),
                }
            cache_data["group_owners"] = group_map
            mtimes["updated_owners_file"] = curr_mtime
            cache_dirty = True

    # 2. Pending Inc Fallback (Id -> IT/NON-IT, Bank Owners, Escalation, DGM, Category)
    pen_inc_path = paths_data.get("pending_inc_file", "")
    if pen_inc_path and os.path.exists(pen_inc_path):
        curr_mtime = os.path.getmtime(pen_inc_path)
        if mtimes.get("pending_inc_file") != curr_mtime or not cache_data["pending_inc_id"]:
            log_callback(f"[Cache] Parsing Pending Inc fallback file: {pen_inc_path}")
            df_pen = _read_sheet_flexible(pen_inc_path, ["Pending Inc (12-10)", "Active SOC Incidents"])
            df_pen.columns = [str(c).strip() for c in df_pen.columns]

            id_map = {}
            for _, row in df_pen.iterrows():
                inc_id = _clean_str(row.get("Id", ""))
                if not inc_id:
                    continue
                id_map[inc_id] = {
                    "IT/NON-IT": _clean_str(row.get("IT/NON-IT", "")),
                    "Bank Owners": _clean_str(row.get("Bank Owners", "")),
                    "Escalation ": _clean_str(row.get("Escalation", "")),
                    "DGM": _clean_str(row.get("DGM", "")),
                    "Category": _clean_str(row.get("Category", "")),
                }
            cache_data["pending_inc_id"] = id_map
            mtimes["pending_inc_file"] = curr_mtime
            cache_dirty = True

    # 3. Pen BOB Lookup (Id -> IT / NON-IT, Application Name/remarks, CM, AGM, DGM/Incharge AGM)
    pen_bob_path = paths_data.get("pen_bob_file", "")
    if pen_bob_path and os.path.exists(pen_bob_path):
        curr_mtime = os.path.getmtime(pen_bob_path)
        if mtimes.get("pen_bob_file") != curr_mtime or not cache_data["pen_bob_id"]:
            log_callback(f"[Cache] Parsing Pen BOB file: {pen_bob_path}")
            df_bob = _read_sheet_flexible(pen_bob_path, ["Pen BOB (12-10)", "BOB SOC Incidents", "BOB SOC"])
            df_bob.columns = [str(c).strip() for c in df_bob.columns]
            col_it_bob = "IT/NON-IT" if "IT/NON-IT" in df_bob.columns else "IT / NON-IT"

            bob_map = {}
            for _, row in df_bob.iterrows():
                inc_id = _clean_str(row.get("Id", ""))
                if not inc_id:
                    continue
                bob_map[inc_id] = {
                    "IT / NON-IT": _clean_str(row.get(col_it_bob, "")),
                    "Application Name/remarks": _clean_str(row.get("Application Name/remarks", "")),
                    "CM": _clean_str(row.get("CM", "")),
                    "AGM": _clean_str(row.get("AGM", "")),
                    "DGM/Incharge AGM": _clean_str(row.get("DGM/Incharge AGM", "")),
                }
            cache_data["pen_bob_id"] = bob_map
            mtimes["pen_bob_file"] = curr_mtime
            cache_dirty = True

    if cache_dirty:
        with open(paths_file, "w", encoding="utf-8") as f:
            json.dump(paths_data, f, indent=2)
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(cache_data, f, indent=2)
        log_callback("[Cache] Saved updated paths.json and sla_breached_cache.json.")
    else:
        log_callback("[Cache] Using cached lookup tables from sla_breached_cache.json.")

    return cache_data


def load_sla_and_team_configs(workspace_dir: Path) -> Tuple[Dict, Set[str]]:
    """Load Urgency->SLA rules and DXC team names from workspace/sla.json and teams_mapping.json."""
    urgency_map = dict(DEFAULT_URGENCY_MAP)
    dxc_teams: Set[str] = set()

    sla_json = workspace_dir / "sla.json"
    if sla_json.exists():
        with open(sla_json, "r", encoding="utf-8") as f:
            raw_sla = json.load(f)
        # Support either {"urgency_map": {...}} or flat {"Severe disruption": {...}}
        mapping_src = raw_sla.get("urgency_map", raw_sla) if isinstance(raw_sla, dict) else {}
        for k, v in mapping_src.items():
            if isinstance(v, dict) and "priority" in v and "hours" in v:
                hrs = float(v["hours"])
                hms = v.get("hms", f"{int(hrs):02d}:00:00")
                urgency_map[k.strip().lower()] = (v["priority"], hms, hrs)

    teams_json = workspace_dir / "teams_mapping.json"
    if teams_json.exists():
        with open(teams_json, "r", encoding="utf-8") as f:
            raw_teams = json.load(f)
        if isinstance(raw_teams, list):
            dxc_teams = {str(t).strip().lower() for t in raw_teams}
        elif isinstance(raw_teams, dict):
            if "dxc_teams" in raw_teams:
                dxc_teams = {str(t).strip().lower() for t in raw_teams["dxc_teams"]}
            else:
                # Support {"WINTEL SUPPORT": "DXC", ...}
                dxc_teams = {
                    str(k).strip().lower()
                    for k, v in raw_teams.items()
                    if str(v).strip().upper() == "DXC"
                }

    return urgency_map, dxc_teams


def process_active_incidents(
    active_df: pd.DataFrame,
    cache: Dict,
    as_on_date: Optional[datetime] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Split active incidents into:
      1. active_soc_df (all groups except BOB SOC TEAM)
      2. bob_soc_df (Service desk group Name == 'BOB SOC TEAM')
    """
    df = active_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    as_on_ts = pd.Timestamp(as_on_date) if as_on_date else pd.Timestamp.now()
    df["_created_dt"] = pd.to_datetime(df["Creation Time"], dayfirst=True, errors="coerce")
    df["_grp_norm"] = df["Service desk group Name"].apply(_clean_str)

    is_bob = df["_grp_norm"].str.upper() == "BOB SOC TEAM"
    raw_bob = df[is_bob].copy()
    raw_active = df[~is_bob].copy()

    # --- 1. Process Active SOC Incidents (Non-BOB) ---
    group_owners = cache.get("group_owners", {})
    pending_inc_id = cache.get("pending_inc_id", {})

    active_rows = []
    for _, row in raw_active.iterrows():
        inc_id = _clean_str(row.get("Id", ""))
        grp_key = _clean_str(row.get("Service desk group Name", "")).lower()

        primary = group_owners.get(grp_key, {})
        it_non_it = primary.get("IT/NON-IT", "")
        bank_owner = primary.get("Bank Owners", "")
        escalation = primary.get("Escalation ", "")
        dgm = primary.get("DGM", "")
        category = primary.get("Category", "")

        # Fallback to Pending Inc by Incident Id if primary lookup returned missing / #N/A / 0
        if _is_missing_lookup(it_non_it):
            fb = pending_inc_id.get(inc_id, {})
            if fb:
                it_non_it = fb.get("IT/NON-IT", "") or "#N/A"
                bank_owner = fb.get("Bank Owners", "") or "#N/A"
                escalation = fb.get("Escalation ", "") or "#N/A"
                dgm = fb.get("DGM", "") or "#N/A"
                category = fb.get("Category", "") or "#N/A"
            else:
                it_non_it = it_non_it or "#N/A"
                bank_owner = bank_owner or "#N/A"
                escalation = escalation or "#N/A"
                dgm = dgm or "#N/A"
                category = category or "#N/A"

        active_rows.append(
            {
                "Id": row.get("Id"),
                "Priority": row.get("Priority"),
                "Title": row.get("Title"),
                "Status": row.get("Status"),
                "Phase Id": row.get("Phase Id"),
                "Service desk group Name": row.get("Service desk group Name"),
                "Service Display label": row.get("Service Display label"),
                "Creation Time": row.get("Creation Time"),
                "Urgency": row.get("Urgency"),
                "DescriptionNew": row.get("DescriptionNew", ""),
                "IT/NON-IT": it_non_it,
                "Bank Owners": bank_owner,
                "Escalation ": escalation,
                "DGM": dgm,
                "Category": category,
                "Aging": _compute_aging_bucket(row["_created_dt"], as_on_ts),
            }
        )

    active_cols = [
        "Id", "Priority", "Title", "Status", "Phase Id",
        "Service desk group Name", "Service Display label", "Creation Time",
        "Urgency", "DescriptionNew", "IT/NON-IT", "Bank Owners",
        "Escalation ", "DGM", "Category", "Aging",
    ]
    active_soc_df = pd.DataFrame(active_rows, columns=active_cols)

    # --- 2. Process BOB SOC Incidents ---
    pen_bob_id = cache.get("pen_bob_id", {})
    bob_rows = []
    for _, row in raw_bob.iterrows():
        inc_id = _clean_str(row.get("Id", ""))
        bob_meta = pen_bob_id.get(inc_id, {})

        bob_rows.append(
            {
                "Id": row.get("Id"),
                "Priority": row.get("Priority"),
                "Title": row.get("Title"),
                "Status": row.get("Status"),
                "Phase Id": row.get("Phase Id"),
                "Service desk group Name": row.get("Service desk group Name"),
                "Service Display label": row.get("Service Display label"),
                "Creation Time": row.get("Creation Time"),
                "Urgency": row.get("Urgency"),
                "DescriptionNew": row.get("DescriptionNew", ""),
                "IT / NON-IT": bob_meta.get("IT / NON-IT", "") or "#N/A",
                "Application Name/remarks": bob_meta.get("Application Name/remarks", "") or "#N/A",
                "CM": bob_meta.get("CM", "") or "#N/A",
                "AGM": bob_meta.get("AGM", "") or "#N/A",
                "DGM/Incharge AGM": bob_meta.get("DGM/Incharge AGM", "") or "#N/A",
                "Aging": _compute_aging_bucket(row["_created_dt"], as_on_ts),
            }
        )

    bob_cols = [
        "Id", "Priority", "Title", "Status", "Phase Id",
        "Service desk group Name", "Service Display label", "Creation Time",
        "Urgency", "DescriptionNew", "IT / NON-IT", "Application Name/remarks",
        "CM", "AGM", "DGM/Incharge AGM", "Aging",
    ]
    bob_soc_df = pd.DataFrame(bob_rows, columns=bob_cols)

    return active_soc_df, bob_soc_df


def process_closed_incidents(
    closed_df: pd.DataFrame,
    urgency_map: Dict,
    dxc_teams: Set[str],
) -> pd.DataFrame:
    """
    Process Closed SOC Incidents replicating Working Active Automation logic:
      - Maps Urgency -> Priority SLA & SLA (In Hours)
      - Computes Resolution Time (In Hours) = Closed Time - Creation Time
      - Marks SLA Status ('Breached' / 'Not Breached') strictly by Resolution Time > SLA Hours
      - Tags DXC/NON DXC ('DXC' vs 'Bank')
    """
    df = closed_df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Handle slight column header variation ('Close Time' vs 'Closed Time')
    close_col = "Closed Time" if "Closed Time" in df.columns else "Close Time"

    closed_rows = []
    for _, row in df.iterrows():
        urg_key = _clean_str(row.get("Urgency", "")).lower()
        prio_sla, sla_hms, sla_hrs = urgency_map.get(urg_key, ("P4", "48:00:00", 48.0))

        c_dt = pd.to_datetime(row.get("Creation Time"), dayfirst=True, errors="coerce")
        cl_dt = pd.to_datetime(row.get(close_col), dayfirst=True, errors="coerce")

        if pd.notna(c_dt) and pd.notna(cl_dt):
            res_td = cl_dt - c_dt
            res_hrs = res_td.total_seconds() / 3600.0
            res_str = _format_timedelta_hms(res_td)
            sla_status = "Breached" if res_hrs > sla_hrs else "Not Breached"
        else:
            res_str = ""
            sla_status = ""

        grp_clean = _clean_str(row.get("Service desk group Name", ""))
        dxc_flag = "DXC" if grp_clean.lower() in dxc_teams else "Bank"

        closed_rows.append(
            {
                "Id": row.get("Id"),
                "Priority": row.get("Priority"),
                "Title": row.get("Title"),
                "Status": row.get("Status"),
                "Phase Id": row.get("Phase Id"),
                "Service desk group Name": row.get("Service desk group Name"),
                "Service Display label": row.get("Service Display label"),
                "Creation Time": row.get("Creation Time"),
                "Urgency": row.get("Urgency"),
                "Closed Time": row.get(close_col),
                "Priority SLA": prio_sla,
                "SLA (In Hours)": sla_hms,
                "Resolution Time (In Hours)": res_str,
                "SLA Status": sla_status,
                "DXC/NON DXC": dxc_flag,
            }
        )

    closed_cols = [
        "Id", "Priority", "Title", "Status", "Phase Id",
        "Service desk group Name", "Service Display label", "Creation Time",
        "Urgency", "Closed Time", "Priority SLA", "SLA (In Hours)",
        "Resolution Time (In Hours)", "SLA Status", "DXC/NON DXC",
    ]
    return pd.DataFrame(closed_rows, columns=closed_cols)


def build_summary_tables(
    active_soc_df: pd.DataFrame,
    closed_soc_df: pd.DataFrame,
) -> Dict:
    """
    Build data structures for:
      1. Left Summary table (IT incidents grouped by Category -> Bank Owners across Aging buckets)
      2. Right Summary table (Closed incidents by Service desk group Name & DXC/NON DXC across Breached/Not Breached P1-P4)
      3. Service Management Summary table (P1 & P2 only)
    """
    aging_cols = ["< 7 Days", ">180 Days", "30-180", "7-30 Days"]

    # 1. Left Summary Table: Filter IT/NON-IT == 'IT'
    it_df = active_soc_df[
        active_soc_df["IT/NON-IT"].apply(lambda x: _clean_str(x).upper() == "IT")
    ].copy()

    it_df["_cat"] = it_df["Category"].apply(lambda x: _clean_str(x) or "#N/A")
    it_df["_owner"] = it_df["Bank Owners"].apply(lambda x: _clean_str(x) or "#N/A")

    left_rows = []
    for cat, cat_grp in it_df.groupby("_cat", sort=True):
        cat_counts = {b: int((cat_grp["Aging"] == b).sum()) for b in aging_cols}
        cat_total = sum(cat_counts.values())
        left_rows.append(
            {
                "label": cat,
                "is_category": True,
                **cat_counts,
                "Grand Total": cat_total,
            }
        )
        for owner, own_grp in cat_grp.groupby("_owner", sort=True):
            own_counts = {b: int((own_grp["Aging"] == b).sum()) for b in aging_cols}
            own_total = sum(own_counts.values())
            left_rows.append(
                {
                    "label": owner,
                    "is_category": False,
                    **own_counts,
                    "Grand Total": own_total,
                }
            )

    left_grand = {b: int((it_df["Aging"] == b).sum()) for b in aging_cols}
    left_grand["Grand Total"] = sum(left_grand.values())

    # 2. Right Summary Table: Closed SOC Incidents by Service desk group Name & DXC/NON DXC
    right_rows = []
    if not closed_soc_df.empty:
        cls = closed_soc_df.copy()
        cls["_grp"] = cls["Service desk group Name"].apply(_clean_str)
        for (grp, dxc_flag), sub in cls.groupby(["_grp", "DXC/NON DXC"], sort=True):
            b_p1 = int(((sub["SLA Status"] == "Breached") & (sub["Priority SLA"] == "P1")).sum())
            b_p2 = int(((sub["SLA Status"] == "Breached") & (sub["Priority SLA"] == "P2")).sum())
            b_p3 = int(((sub["SLA Status"] == "Breached") & (sub["Priority SLA"] == "P3")).sum())
            b_p4 = int(((sub["SLA Status"] == "Breached") & (sub["Priority SLA"] == "P4")).sum())
            nb_p2 = int(((sub["SLA Status"] == "Not Breached") & (sub["Priority SLA"] == "P2")).sum())
            nb_p3 = int(((sub["SLA Status"] == "Not Breached") & (sub["Priority SLA"] == "P3")).sum())
            nb_p4 = int(((sub["SLA Status"] == "Not Breached") & (sub["Priority SLA"] == "P4")).sum())
            total = b_p1 + b_p2 + b_p3 + b_p4 + nb_p2 + nb_p3 + nb_p4
            right_rows.append(
                {
                    "Service desk group Name": grp,
                    "DXC/NON DXC": dxc_flag,
                    "B_P1": b_p1,
                    "B_P2": b_p2,
                    "B_P3": b_p3,
                    "B_P4": b_p4,
                    "NB_P2": nb_p2,
                    "NB_P3": nb_p3,
                    "NB_P4": nb_p4,
                    "Grand Total": total,
                }
            )

    # 3. Service Management Summary Table: Filtered to P1 & P2 (where any P1/P2 count > 0)
    sm_rows = []
    for r in right_rows:
        sm_total = r["B_P1"] + r["B_P2"] + r["NB_P2"]
        if sm_total > 0:
            sm_rows.append(
                {
                    "Service desk group Name": r["Service desk group Name"],
                    "DXC/NON DXC": r["DXC/NON DXC"],
                    "B_P1": r["B_P1"],
                    "B_P2": r["B_P2"],
                    "NB_P2": r["NB_P2"],
                    "Grand Total": sm_total,
                }
            )

    return {
        "left_rows": left_rows,
        "left_grand": left_grand,
        "right_rows": right_rows,
        "sm_rows": sm_rows,
    }


def write_styled_report(
    output_path: str,
    active_soc_df: pd.DataFrame,
    bob_soc_df: pd.DataFrame,
    closed_soc_df: pd.DataFrame,
    summaries: Dict,
) -> None:
    """Write and style the 5-sheet SLA Breached Incidents workbook."""
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Shared styles
    thin_side = Side(style="thin", color="BFBFBF")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    sub_hdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    cat_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    breach_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    sub_hdr_font = Font(name="Calibri", size=11, bold=True, color="000000")
    bold_font = Font(name="Calibri", size=11, bold=True)
    reg_font = Font(name="Calibri", size=11, bold=False)

    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center")

    # =========================================================================
    # SHEET 1: Summary
    # =========================================================================
    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "IT/NON-IT"
    ws_sum["B1"] = "IT"
    ws_sum["A1"].font = bold_font
    ws_sum["B1"].font = bold_font

    # Left Table Headers (Rows 3-4, Cols A-F)
    ws_sum["A3"] = "Count of Bank Owners"
    ws_sum["B3"] = "Column Labels"
    ws_sum.merge_cells("B3:F3")
    left_headers = ["Row Labels", "< 7 Days", ">180 Days", "30-180", "7-30 Days", "Grand Total"]
    for c_idx, h in enumerate(left_headers, start=1):
        cell_top = ws_sum.cell(3, c_idx)
        cell_top.fill = hdr_fill
        cell_top.font = hdr_font
        cell_top.alignment = center_align
        cell_top.border = grid_border

        cell_sub = ws_sum.cell(4, c_idx, h)
        cell_sub.fill = sub_hdr_fill
        cell_sub.font = sub_hdr_font
        cell_sub.alignment = center_align
        cell_sub.border = grid_border

    # Populate Left Table
    r_cursor = 5
    for item in summaries["left_rows"]:
        vals = [
            item["label"],
            item["< 7 Days"] or None,
            item[">180 Days"] or None,
            item["30-180"] or None,
            item["7-30 Days"] or None,
            item["Grand Total"],
        ]
        for c_idx, v in enumerate(vals, start=1):
            cell = ws_sum.cell(r_cursor, c_idx, v)
            cell.border = grid_border
            cell.alignment = left_align if c_idx == 1 else center_align
            if item["is_category"]:
                cell.fill = cat_fill
                cell.font = bold_font
            else:
                cell.font = bold_font if c_idx == 6 else reg_font
        r_cursor += 1

    # Left Grand Total
    lg = summaries["left_grand"]
    lg_vals = ["Grand Total", lg["< 7 Days"], lg[">180 Days"], lg["30-180"], lg["7-30 Days"], lg["Grand Total"]]
    for c_idx, v in enumerate(lg_vals, start=1):
        cell = ws_sum.cell(r_cursor, c_idx, v)
        cell.fill = total_fill
        cell.font = bold_font
        cell.border = grid_border
        cell.alignment = left_align if c_idx == 1 else center_align

    # Right Table Headers (Rows 3-4, Cols H-Q -> col 8 to 17)
    ws_sum.cell(3, 8, "Service desk group Name")
    ws_sum.cell(3, 9, "DXC/NON DXC")
    ws_sum.cell(3, 10, "Breached")
    ws_sum.merge_cells(start_row=3, start_column=10, end_row=3, end_column=13)
    ws_sum.cell(3, 14, "Not Breached")
    ws_sum.merge_cells(start_row=3, start_column=14, end_row=3, end_column=16)
    ws_sum.cell(3, 17, "Grand Total")

    right_sub_headers = {10: "P1", 11: "P2", 12: "P3", 13: "P4", 14: "P2", 15: "P3", 16: "P4"}
    for c_idx in range(8, 18):
        c3 = ws_sum.cell(3, c_idx)
        c3.fill = hdr_fill
        c3.font = hdr_font
        c3.alignment = center_align
        c3.border = grid_border

        c4 = ws_sum.cell(4, c_idx, right_sub_headers.get(c_idx))
        c4.fill = sub_hdr_fill
        c4.font = sub_hdr_font
        c4.alignment = center_align
        c4.border = grid_border

    # Populate Right Table
    r_right = 5
    totals_right = [0] * 8  # B_P1..NB_P4 + Grand Total
    for item in summaries["right_rows"]:
        vals = [
            item["Service desk group Name"],
            item["DXC/NON DXC"],
            item["B_P1"] or None,
            item["B_P2"] or None,
            item["B_P3"] or None,
            item["B_P4"] or None,
            item["NB_P2"] or None,
            item["NB_P3"] or None,
            item["NB_P4"] or None,
            item["Grand Total"],
        ]
        for idx, v in enumerate(vals):
            c_idx = 8 + idx
            cell = ws_sum.cell(r_right, c_idx, v)
            cell.border = grid_border
            cell.alignment = left_align if idx == 0 else center_align
            cell.font = bold_font if idx in (0, 9) else reg_font
            if idx >= 2 and isinstance(v, int):
                totals_right[idx - 2] += v
        r_right += 1

    # Right Grand Total
    ws_sum.cell(r_right, 8, "Grand Total").font = bold_font
    ws_sum.cell(r_right, 8).fill = total_fill
    ws_sum.cell(r_right, 8).border = grid_border
    ws_sum.cell(r_right, 9, None).fill = total_fill
    ws_sum.cell(r_right, 9).border = grid_border
    for idx, tot in enumerate(totals_right):
        cell = ws_sum.cell(r_right, 10 + idx, tot)
        cell.fill = total_fill
        cell.font = bold_font
        cell.alignment = center_align
        cell.border = grid_border

    # =========================================================================
    # SHEET 2: Service Management Summary (P1 & P2 Only)
    # =========================================================================
    ws_sm = wb.create_sheet("Service Management Summary")
    ws_sm.cell(1, 1, "Service desk group Name")
    ws_sm.cell(1, 2, "DXC/NON DXC")
    ws_sm.cell(1, 3, "Breached")
    ws_sm.merge_cells("C1:D1")
    ws_sm.cell(1, 5, "Not Breached")
    ws_sm.cell(1, 6, "Grand Total")

    sm_sub = {3: "P1", 4: "P2", 5: "P2"}
    for c_idx in range(1, 7):
        c1 = ws_sm.cell(1, c_idx)
        c1.fill = hdr_fill
        c1.font = hdr_font
        c1.alignment = center_align
        c1.border = grid_border

        c2 = ws_sm.cell(2, c_idx, sm_sub.get(c_idx))
        c2.fill = sub_hdr_fill
        c2.font = sub_hdr_font
        c2.alignment = center_align
        c2.border = grid_border

    r_sm = 3
    sm_totals = [0, 0, 0, 0]
    for item in summaries["sm_rows"]:
        vals = [
            item["Service desk group Name"],
            item["DXC/NON DXC"],
            item["B_P1"] or None,
            item["B_P2"] or None,
            item["NB_P2"] or None,
            item["Grand Total"],
        ]
        for idx, v in enumerate(vals):
            cell = ws_sm.cell(r_sm, idx + 1, v)
            cell.border = grid_border
            cell.alignment = left_align if idx == 0 else center_align
            cell.font = bold_font if idx in (0, 5) else reg_font
            if idx >= 2 and isinstance(v, int):
                sm_totals[idx - 2] += v
        r_sm += 1

    ws_sm.cell(r_sm, 1, "Grand Total").font = bold_font
    ws_sm.cell(r_sm, 1).fill = total_fill
    ws_sm.cell(r_sm, 1).border = grid_border
    ws_sm.cell(r_sm, 2, None).fill = total_fill
    ws_sm.cell(r_sm, 2).border = grid_border
    for idx, tot in enumerate(sm_totals):
        cell = ws_sm.cell(r_sm, 3 + idx, tot)
        cell.fill = total_fill
        cell.font = bold_font
        cell.alignment = center_align
        cell.border = grid_border

    # =========================================================================
    # SHEETS 3, 4, 5: Data Sheets
    # =========================================================================
    data_sheets = [
        ("Active SOC Incidents", active_soc_df),
        ("BOB SOC Incidents", bob_soc_df),
        ("Closed SOC Incidents", closed_soc_df),
    ]
    for sheet_name, df in data_sheets:
        ws = wb.create_sheet(sheet_name)
        for c_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(1, c_idx, col_name)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = center_align
            cell.border = grid_border

        for r_idx, row_vals in enumerate(df.itertuples(index=False), start=2):
            is_breached = (
                sheet_name == "Closed SOC Incidents"
                and len(row_vals) >= 14
                and str(row_vals[13]) == "Breached"
            )
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(r_idx, c_idx, None if pd.isna(val) else val)
                cell.font = reg_font
                cell.border = grid_border
                if is_breached:
                    cell.fill = breach_fill

        ws.freeze_panes = "A2"

    # Auto-fit column widths (with reasonable caps for DescriptionNew)
    for ws in wb.worksheets:
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            header_val = str(col[0].value or "")
            if header_val == "DescriptionNew":
                ws.column_dimensions[col_letter].width = 45
                continue
            max_len = 0
            for cell in col[:200]:
                val_str = str(cell.value or "")
                max_len = max(max_len, min(len(val_str), 42))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    wb.save(output_path)


def generate_sla_breached_report(
    active_file: str,
    closed_file: str,
    updated_owners_file: Optional[str] = None,
    pending_inc_file: Optional[str] = None,
    pen_bob_file: Optional[str] = None,
    output_path: Optional[str] = None,
    as_on_date: Optional[str] = None,
    workspace_dir: Optional[str] = None,
    log_callback: Callable[[str], None] = print,
) -> Dict:
    """
    Main orchestrator function for SLA Breached Incidents report.
    Designed to be called directly from CLI or from main.py GUI.
    """
    if not os.path.exists(active_file):
        raise FileNotFoundError(f"Active incidents file not found: {active_file}")
    if not os.path.exists(closed_file):
        raise FileNotFoundError(f"Closed incidents file not found: {closed_file}")

    # Resolve workspace directory (defaults to ../../workspace relative to SLA Breached/Code/)
    if workspace_dir:
        ws_path = Path(workspace_dir).resolve()
    else:
        ws_path = Path(__file__).resolve().parents[2] / "workspace"

    log_callback(f"Using workspace directory: {ws_path}")

    # 1. Sync & load lookup cache (only re-parses Excel files when updated)
    cache = sync_lookup_cache(
        workspace_dir=ws_path,
        updated_owners_file=updated_owners_file,
        pending_inc_file=pending_inc_file,
        pen_bob_file=pen_bob_file,
        log_callback=log_callback,
    )

    # 2. Load SLA & DXC team rules from workspace/sla.json and teams_mapping.json
    urgency_map, dxc_teams = load_sla_and_team_configs(ws_path)

    # 3. Parse cutoff date for Aging calculation
    as_on_dt = pd.to_datetime(as_on_date, dayfirst=True).to_pydatetime() if as_on_date else datetime.now()

    # 4. Read & process Active Incidents (splits BOB SOC TEAM vs Active SOC Incidents)
    log_callback(f"Reading active incidents: {active_file}")
    raw_active_df = pd.read_excel(active_file)
    active_soc_df, bob_soc_df = process_active_incidents(raw_active_df, cache, as_on_dt)
    log_callback(
        f"Processed Active Incidents -> Active SOC: {len(active_soc_df)}, BOB SOC: {len(bob_soc_df)}"
    )

    # 5. Read & process Closed Incidents
    log_callback(f"Reading closed incidents: {closed_file}")
    raw_closed_df = pd.read_excel(closed_file)
    closed_soc_df = process_closed_incidents(raw_closed_df, urgency_map, dxc_teams)
    breached_count = int((closed_soc_df["SLA Status"] == "Breached").sum())
    dxc_breached_count = int(
        ((closed_soc_df["SLA Status"] == "Breached") & (closed_soc_df["DXC/NON DXC"] == "DXC")).sum()
    )
    log_callback(
        f"Processed Closed Incidents -> Total: {len(closed_soc_df)}, "
        f"Breached: {breached_count} (DXC Breached to verify: {dxc_breached_count})"
    )

    # 6. Build Summary & Service Management Summary tables
    summaries = build_summary_tables(active_soc_df, closed_soc_df)

    # 7. Determine output path and save formatted workbook
    if not output_path:
        date_tag = as_on_dt.strftime("%d-%m-%Y")
        output_path = str(ws_path / f"SLA Breached Incidents - {date_tag}.xlsx")

    write_styled_report(output_path, active_soc_df, bob_soc_df, closed_soc_df, summaries)
    log_callback(f"Report generated successfully: {output_path}")

    return {
        "output_file": output_path,
        "active_soc_count": len(active_soc_df),
        "bob_soc_count": len(bob_soc_df),
        "closed_count": len(closed_soc_df),
        "breached_count": breached_count,
        "dxc_breached_count": dxc_breached_count,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate SLA Breached Incidents Report")
    parser.add_argument("--active", required=True, help="Full path to downloaded Active Incidents .xlsx")
    parser.add_argument("--closed", required=True, help="Full path to downloaded Closed Incidents .xlsx")
    parser.add_argument("--owners", default=None, help="Optional updated Owners Excel file path")
    parser.add_argument("--pending-inc", default=None, help="Optional updated Pending Inc Excel file path")
    parser.add_argument("--pen-bob", default=None, help="Optional updated Pen BOB Excel file path")
    parser.add_argument("--output", default=None, help="Optional output Excel file path")
    parser.add_argument("--date", default=None, help="Optional As-On Date (DD-MM-YYYY) for Aging calculation")
    parser.add_argument("--workspace", default=str(BASE_DIR.parent.parent / "workspace"), help="Optional path to workspace folder")

    args = parser.parse_args()
    generate_sla_breached_report(
        active_file=args.active,
        closed_file=args.closed,
        updated_owners_file=args.owners,
        pending_inc_file=args.pending_inc,
        pen_bob_file=args.pen_bob,
        output_path=args.output,
        as_on_date=args.date,
        workspace_dir=args.workspace,
    )