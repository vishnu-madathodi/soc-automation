"""Python code for doing ROC for SOC:

1. Get the last report and the current open incidents in the same folder
2. Generate a new report containing all the required information.
"""

import os
import json
import subprocess
from datetime import datetime
from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill, Border, Side

import warnings
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    module="openpyxl.styles.stylesheet",
)

URGENCY_TO_PRIORITY = {
    "urgency_mapping": {
        "Total loss of service": {
            "priority": "P1",
            "sla": "1:00:00",
            "sla_hours": 1,
        },
        "Severe disruption": {
            "priority": "P2",
            "sla": "4:00:00",
            "sla_hours": 4,
        },
        "Slight disruption": {
            "priority": "P3",
            "sla": "48:00:00",
            "sla_hours": 48,
        },
        "No disruption": {
            "priority": "P4",
            "sla": "48:00:00",
            "sla_hours": 48,
        },
    }
}

SHIFT_LABELS = {
    "1": "2.1 SOC 07AM to 03PM",
    "2": "2.1 SOC 03PM to 10PM",
    "3": "2.1 SOC 10PM to 07AM",
}


# Function to automatically set the shift times: returns number
def detect_default_shift(now: datetime | None = None) -> str:
    current_time = now or datetime.now()
    hour = current_time.hour

    if 8 <= hour < 16:
        return "1"
    elif 16 <= hour < 23:
        return "2"
    return "3"


# Function to load configuration files: returns a set
def load_config(config_path: str | Path) -> set[str]:
    path = Path(config_path)
    if not path.is_file():
        raise FileNotFoundError(f"Config file not found at: {path}")

    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    raw_teams = data.get("dxc_teams", [])
    return {" ".join(str(team).split()).lower() for team in raw_teams}


# Function to scan for the target files: returns the 2 file names as tuple
def discover_input_files(folder_path: str) -> tuple[Path, Path]:
    folder = Path(folder_path)

    incident_files = []
    soc_files = []

    for file in folder.iterdir():
        if not file.is_file() or file.suffix.lower() != ".xlsx" or file.name.startswith("~$"):
            continue

        if file.name.startswith("Incident_"):
            incident_files.append(file)
        elif file.name.startswith("2.1 SOC"):
            soc_files.append(file)

    if len(incident_files) != 1:
        raise FileNotFoundError(f"Expected exactly 1 'Incident_' file in {folder}, found {len(incident_files)}.")

    if len(soc_files) != 1:
        raise FileNotFoundError(f"Expected exactly 1 '2.1 SOC' file in {folder}, found {len(soc_files)}.")

    return incident_files[0], soc_files[0]

#helper function to get priority count
def get_priority_counts(df: pd.DataFrame) -> dict[str, int]:
    """Return counts of P1, P2, P3, P4 from a DataFrame."""
    prio_col = "SOC Priority" if "SOC Priority" in df.columns else "Priority.1"
    if prio_col not in df.columns or df.empty:
        return {"P1": 0, "P2": 0, "P3": 0, "P4": 0}

    counts = (
        df[prio_col]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
        .value_counts()
    )
    return {p: int(counts.get(p, 0)) for p in ("P1", "P2", "P3", "P4")}

# Function to read previous shift data: return a tuple of df and sheet name
def read_previous_soc_sheet(file_path: str | Path) -> tuple[pd.DataFrame, str]:
    with pd.ExcelFile(file_path) as excel_file:
        prev_sheet_name = excel_file.sheet_names[1]

    prev_df = pd.read_excel(file_path, sheet_name=prev_sheet_name, header=0)
    prev_df.columns = prev_df.columns.astype(str).str.strip()

    if prev_df.empty:
        print(f"Warning: First sheet '{prev_sheet_name}' in {file_path} is empty.")

    return prev_df, prev_sheet_name


# Function to read open incidents, create priority and DXC?: columns: returns df
def enrich_incident_data(file_path: str | Path, dxc_teams: set[str]) -> pd.DataFrame:
    inc_df = pd.read_excel(file_path)
    inc_df.columns = inc_df.columns.astype(str).str.strip()

    if inc_df.empty:
        print(f"Warning: Incident file {file_path} is empty.")

    required_cols = {"Urgency", "Service desk group Name"}
    missing_cols = required_cols - set(inc_df.columns)
    if missing_cols:
        raise ValueError(f"Missing required columns in Incident file: {missing_cols}")

    urgency_map = {
        " ".join(k.split()).lower(): v["priority"]
        for k, v in URGENCY_TO_PRIORITY["urgency_mapping"].items()
    }

    normalized_urgency = (
        inc_df["Urgency"]
        .fillna("")
        .astype(str)
        .apply(lambda x: " ".join(x.split()).lower())
    )
    inc_df["SOC Priority"] = (
        normalized_urgency.map(urgency_map).astype("object").fillna("Unknown")
    )

    normalized_group = (
        inc_df["Service desk group Name"]
        .fillna("")
        .astype(str)
        .apply(lambda x: " ".join(x.split()).lower())
    )
    inc_df["DXC/Non DXC"] = normalized_group.apply(
        lambda group: "DXC" if group in dxc_teams else "Non DXC"
    )

    return inc_df


# Function to normalize ids etc:
def _normalize_id_series(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.removesuffix(".0")
    )


# Function to check the status in both sheets and finalize: returns tuple df
def reconcile_statuses(inc_df: pd.DataFrame, prev_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    sheet1: pd.DataFrame = inc_df.copy()
    sheet2: pd.DataFrame = prev_df.copy()

    if "Id" not in sheet1.columns:
        raise ValueError(f"Missing required column 'Id' in Incident sheet. Found: {list(sheet1.columns)}")
    if not {"Id", "Status"}.issubset(sheet2.columns):
        missing = {"Id", "Status"} - set(sheet2.columns)
        raise ValueError(f"Missing required columns in previous SOC sheet: {missing}. Found: {list(sheet2.columns)}")

    inc_ids = _normalize_id_series(sheet1["Id"])
    prev_ids = _normalize_id_series(sheet2["Id"])

    inc_id_set = {val for val in inc_ids if val}
    prev_id_set = {val for val in prev_ids if val}

    if "Status" in sheet1.columns:
        sheet1 = sheet1.drop(columns=["Status"])

    sheet1_statuses = inc_ids.apply(
        lambda ticket_id: "CF" if ticket_id in prev_id_set else "New"
    )
    sheet1.insert(1, "Status", sheet1_statuses)

    sheet2["Status"] = prev_ids.apply(
        lambda ticket_id: "CF" if ticket_id in inc_id_set else "Closed"
    )

    return sheet1, sheet2

#helper function for build summary to copy to clipboard: 
def _copy_to_clipboard(text: str) -> None:
    subprocess.run(["clip"], input=text.encode("utf-16le"), check=True)


#function to create summary table: return df
def build_group_summary_df(sheet1_df: pd.DataFrame) -> pd.DataFrame:
    if sheet1_df.empty:
        summary_df = pd.DataFrame(columns=["Service desk group Name", "DXC/Non DXC", "Count"])
        summary_text = (
            "Overall Open alerts - 0\n"
            "(DXC - 0, Non DXC - 0)\n"
            "Top Contributors:\n"
            "None"
        )
        _copy_to_clipboard(summary_text)
        return summary_df

    temp = sheet1_df.copy()
    temp["Service desk group Name"] = (
        temp["Service desk group Name"]
        .fillna("Unassigned")
        .astype(str)
        .apply(lambda x: " ".join(x.split()))
    )

    summary_df = (
        temp.groupby(["Service desk group Name", "DXC/Non DXC"], as_index=False)
        .size()
        .rename(columns={"size": "Count"})
        .sort_values(by="Count", ascending=False, kind="mergesort")
        .reset_index(drop=True)
    )

    # Calculate totals and top 3 contributors from summary_df
    total_count = int(summary_df["Count"].sum())
    dxc_count = int(summary_df.loc[summary_df["DXC/Non DXC"] == "DXC", "Count"].sum())
    non_dxc_count = int(summary_df.loc[summary_df["DXC/Non DXC"] == "Non DXC", "Count"].sum())

    top_3 = summary_df.head(3)
    top_lines = [
        f"{row['Service desk group Name']} - {row['Count']}"
        for _, row in top_3.iterrows()
    ]

    summary_text = (
        f"Overall Open alerts - {total_count}\n"
        f"(DXC - {dxc_count}, Non DXC - {non_dxc_count})\n"
        "Top Contributors:\n"
        + "\n".join(top_lines)
    )

    _copy_to_clipboard(summary_text)
    return summary_df


# Function to create a new workbook and write everything: returns the final path
def write_output_workbook(output_path: str, inc_df: pd.DataFrame, prev_df: pd.DataFrame, prev_sheet_name: str, summary_sheet: pd.DataFrame, count_sheet :pd.DataFrame, shift_choice: str) -> str:
    choice_key = str(shift_choice).strip()
    if choice_key not in SHIFT_LABELS:
        raise ValueError(f"Invalid shift_choice '{shift_choice}'. Must be 1, 2, or 3.")

    shift_label = SHIFT_LABELS[choice_key]
    sheet1_name = shift_label.removeprefix("2.1 SOC ")
    sheet2_name = str(prev_sheet_name).strip()[:31]

    if sheet1_name.lower() == sheet2_name.lower():
        sheet2_name = f"{sheet2_name[:26]}_Prev"

    out_dir = Path(output_path)
    out_dir.mkdir(parents=True, exist_ok=True)

    final_file = out_dir / f"{shift_label}.xlsx"

    header_fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    thin = Side(style="thin", color="000000")
    all_borders = Border(left=thin, right=thin, top=thin, bottom=thin)

    with pd.ExcelWriter(final_file, engine="openpyxl") as writer:
        summary_sheet.to_excel(writer, sheet_name="Summary", index=False)
        inc_df.to_excel(writer, sheet_name=sheet1_name, index=False)
        prev_df.to_excel(writer, sheet_name=sheet2_name, index=False)
        count_sheet.to_excel(writer, sheet_name="Count", index=False)

        for name in (sheet1_name, sheet2_name, "Summary"):
            ws = writer.sheets[name]
            for row in ws.iter_rows():
                for cell in row:
                    cell.border = all_borders
                    if cell.row == 1:
                        cell.fill = header_fill
                        cell.font = header_font
                    elif name == "Summary" and cell.row in (2, 3, 4):
                        cell.fill = yellow_fill                        

    return str(final_file)


# Function to handle everything and all other calls: returns final path
def generate_shift_report(folder_path: str, shift_choice: str | None = None, config_path: str | Path | None = None, output_path: str | None = None):
    try:
        # Safety checks
        if not shift_choice:
            shift_choice = detect_default_shift()

        if not Path(folder_path).is_dir():
            print(f"No such folder exists: {folder_path}")
            return

        if config_path is None:
            config_path = Path(__file__).resolve().parent / "config.json"

        # Calling helper functions
        dxc_teams = load_config(config_path)
        incident_file_name, soc_file_name = discover_input_files(folder_path)
        prev_df, prev_sheet_name = read_previous_soc_sheet(soc_file_name)
        prev_soc_count = get_priority_counts(prev_df)
        inc_df = enrich_incident_data(incident_file_name, dxc_teams)
        sheet1, sheet2 = reconcile_statuses(inc_df, prev_df)
        current_soc_count = get_priority_counts(sheet1)
        new_soc_count = get_priority_counts(sheet1[sheet1["Status"].str.strip().str.upper() == "NEW"])
        closed_soc_count = get_priority_counts(sheet2[sheet2["Status"].str.strip().str.upper() == "CLOSED"])
        count_df = pd.DataFrame([
            prev_soc_count, new_soc_count, closed_soc_count, current_soc_count
        ])
        summary_df = build_group_summary_df(sheet1)

        if output_path is None:
            output_path = os.path.join(folder_path, "Report")

        final_path = write_output_workbook(output_path, sheet1, sheet2, prev_sheet_name, summary_df, count_df, shift_choice)

        print(f"Report is generated at: {final_path}")

    except Exception as error:
        print(f"Something went wrong: {error}")


# Main function
def main():
    folder_path = input("Enter the folder path: ").strip().strip('"')
    shift_choice = input("Enter the shift choice: ").strip()
    generate_shift_report(folder_path, shift_choice)


if __name__ == "__main__":
    main()