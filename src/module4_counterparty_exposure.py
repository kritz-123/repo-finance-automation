from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# Base project directory
BASE_DIR = Path(__file__).resolve().parent.parent

# Input files
COUNTERPARTY_FILE = BASE_DIR / "data" / "input" / "counterparty_limits.xlsx"
REPO_FILE = BASE_DIR / "data" / "input" / "repo_trades.xlsx"

# Output file
OUTPUT_FILE = BASE_DIR / "data" / "output" / "counterparty_limit_alerts.xlsx"

print("Step 1: Loading input files...")

# Read Excel files
counterparty = pd.read_excel(COUNTERPARTY_FILE)
repo = pd.read_excel(REPO_FILE)

# Filter active trades
active_repo = repo[
    repo["Trade Status"].str.upper().isin(["OPEN", "ACTIVE"])
].copy()

print("Step 2: Calculating exposures...")

# Group repo exposures
exposure_summary = (
    active_repo
    .groupby(["Counterparty", "Direction"])["Notional Amount"]
    .sum()
    .reset_index()
)

# Pivot repo vs reverse repo
exposure_pivot = exposure_summary.pivot_table(
    index="Counterparty",
    columns="Direction",
    values="Notional Amount",
    aggfunc="sum",
    fill_value=0
).reset_index()

# Ensure columns exist
if "Repo" not in exposure_pivot.columns:
    exposure_pivot["Repo"] = 0

if "Reverse" not in exposure_pivot.columns:
    exposure_pivot["Reverse"] = 0

# Rename columns
exposure_pivot = exposure_pivot.rename(columns={
    "Repo": "Calculated Repo Exposure",
    "Reverse": "Calculated Reverse Repo Exposure"
})

# Net exposure
exposure_pivot["Calculated Net Exposure"] = (
    exposure_pivot["Calculated Repo Exposure"]
    - exposure_pivot["Calculated Reverse Repo Exposure"]
)

print("Step 3: Joining with counterparty limits...")

# Merge data
report = counterparty.merge(
    exposure_pivot,
    on="Counterparty",
    how="left"
)

# Fill missing values
exposure_cols = [
    "Calculated Repo Exposure",
    "Calculated Reverse Repo Exposure",
    "Calculated Net Exposure"
]

report[exposure_cols] = report[exposure_cols].fillna(0)

# Utilization %
report["Calculated Utilization Pct"] = (
    report["Calculated Net Exposure"]
    / report["Approved Repo Limit"]
)

# Status logic
def assign_status(utilization):
    if utilization >= 1:
        return "Breach"
    elif utilization >= 0.8:
        return "Watch"
    else:
        return "OK"

report["Calculated Limit Status"] = (
    report["Calculated Utilization Pct"]
    .apply(assign_status)
)

# Variance checks
report["Exposure Variance"] = (
    report["Calculated Net Exposure"]
    - report["Net Exposure"]
)

report["Utilization Variance"] = (
    report["Calculated Utilization Pct"]
    - report["Utilization Pct"]
)

print("Step 4: Creating summary report...")

# Summary table
summary = (
    report.groupby("Calculated Limit Status")
    .agg(
        Counterparty_Count=("Counterparty", "count"),
        Total_Net_Exposure=("Calculated Net Exposure", "sum"),
        Average_Utilization=("Calculated Utilization Pct", "mean")
    )
    .reset_index()
)

# Save Excel
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    report.to_excel(
        writer,
        sheet_name="Limit Monitoring Report",
        index=False
    )

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

print("Step 5: Applying Excel formatting...")

# Load workbook
wb = load_workbook(OUTPUT_FILE)

# Main worksheet
ws = wb["Limit Monitoring Report"]

# Colors
green_fill = PatternFill(
    start_color="C6EFCE",
    end_color="C6EFCE",
    fill_type="solid"
)

yellow_fill = PatternFill(
    start_color="FFF2CC",
    end_color="FFF2CC",
    fill_type="solid"
)

red_fill = PatternFill(
    start_color="F4CCCC",
    end_color="F4CCCC",
    fill_type="solid"
)

header_fill = PatternFill(
    start_color="D9EAF7",
    end_color="D9EAF7",
    fill_type="solid"
)

# Header formatting
for cell in ws[1]:
    cell.fill = header_fill
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")

# Find status column
status_col = None

for idx, cell in enumerate(ws[1], start=1):
    if cell.value == "Calculated Limit Status":
        status_col = idx
        break

# Apply row highlighting
if status_col:
    for row in range(2, ws.max_row + 1):

        status = ws.cell(
            row=row,
            column=status_col
        ).value

        if status == "Breach":
            fill = red_fill

        elif status == "Watch":
            fill = yellow_fill

        else:
            fill = green_fill

        for col in range(1, ws.max_column + 1):
            ws.cell(
                row=row,
                column=col
            ).fill = fill

# Percentage formatting
for row in ws.iter_rows(min_row=2):

    for cell in row:

        header = ws.cell(
            row=1,
            column=cell.column
        ).value

        if (
            "Pct" in str(header)
            or "Utilization" in str(header)
        ):
            cell.number_format = "0.00%"

# Auto-fit columns
for sheet in wb.sheetnames:

    worksheet = wb[sheet]

    for col in worksheet.columns:

        max_length = 0

        column_letter = get_column_letter(
            col[0].column
        )

        for cell in col:

            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass

        adjusted_width = min(max_length + 2, 35)

        worksheet.column_dimensions[
            column_letter
        ].width = adjusted_width

# Save workbook
wb.save(OUTPUT_FILE)

print("Done.")
print(f"Counterparty limit report created here:\n{OUTPUT_FILE}")