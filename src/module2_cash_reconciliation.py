from pathlib import Path
import pandas as pd
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent.parent

REPO_FILE = BASE_DIR / "data" / "input" / "repo_trades.xlsx"
CASH_FILE = BASE_DIR / "data" / "input" / "cash_balances.xlsx"
OUTPUT_FILE = BASE_DIR / "data" / "output" / "cash_reconciliation_report.xlsx"


def clean_column_names(df):
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
        .str.replace("-", "_")
    )
    return df


def format_excel_sheet(sheet, df):
    # Freeze header row
    sheet.freeze_panes = "A2"

    # Add filters
    sheet.auto_filter.ref = sheet.dimensions

    # Header style
    header_fill = PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid")
    header_font = Font(bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    # Auto-adjust column width
    for col_idx, column_name in enumerate(df.columns, start=1):
        max_length = max(
            df[column_name].astype(str).map(len).max(),
            len(column_name)
        )
        sheet.column_dimensions[get_column_letter(col_idx)].width = min(max_length + 3, 35)


def main():
    print("Step 1: Loading input files...")

    repo = pd.read_excel(REPO_FILE)
    cash = pd.read_excel(CASH_FILE)

    repo = clean_column_names(repo)
    cash = clean_column_names(cash)

    required_cash_cols = [
        "balance_id",
        "as_of_date",
        "fund",
        "account",
        "currency",
        "custodian",
        "opening_cash_balance",
        "repo_cash_movement",
        "collateral_margin_movement",
        "interest_movement",
        "ending_cash_balance",
        "reconciliation_status",
    ]

    missing_cash_cols = [col for col in required_cash_cols if col not in cash.columns]

    if missing_cash_cols:
        raise ValueError(f"Missing columns in cash_balances.xlsx: {missing_cash_cols}")

    print("Step 2: Calculating expected ending cash balance...")

    cash["expected_ending_cash_balance"] = (
        cash["opening_cash_balance"]
        + cash["repo_cash_movement"]
        + cash["collateral_margin_movement"]
        + cash["interest_movement"]
    )

    cash["cash_break_amount"] = (
        cash["ending_cash_balance"] - cash["expected_ending_cash_balance"]
    )

    cash["cash_recon_status"] = cash["cash_break_amount"].apply(
        lambda x: "Matched" if abs(x) < 0.01 else "Break"
    )

    print("Step 3: Creating summaries...")

    summary = cash.groupby("cash_recon_status").agg(
        record_count=("balance_id", "count"),
        total_cash_break=("cash_break_amount", "sum")
    ).reset_index()

    fund_summary = cash.groupby(["fund", "currency"]).agg(
        record_count=("balance_id", "count"),
        total_opening_cash=("opening_cash_balance", "sum"),
        total_repo_cash_movement=("repo_cash_movement", "sum"),
        total_margin_movement=("collateral_margin_movement", "sum"),
        total_interest_movement=("interest_movement", "sum"),
        total_ending_cash=("ending_cash_balance", "sum"),
        total_cash_break=("cash_break_amount", "sum")
    ).reset_index()

    print("Step 4: Saving formatted Excel report...")

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        cash.to_excel(writer, sheet_name="Cash Reconciliation", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)
        fund_summary.to_excel(writer, sheet_name="Fund Summary", index=False)

        cash_sheet = writer.sheets["Cash Reconciliation"]
        summary_sheet = writer.sheets["Summary"]
        fund_sheet = writer.sheets["Fund Summary"]

        format_excel_sheet(cash_sheet, cash)
        format_excel_sheet(summary_sheet, summary)
        format_excel_sheet(fund_sheet, fund_summary)

        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

        status_col_idx = list(cash.columns).index("cash_recon_status") + 1
        break_col_idx = list(cash.columns).index("cash_break_amount") + 1

        for row in range(2, len(cash) + 2):
            status_cell = cash_sheet.cell(row=row, column=status_col_idx)
            break_cell = cash_sheet.cell(row=row, column=break_col_idx)

            if status_cell.value == "Matched":
                status_cell.fill = green_fill

            elif status_cell.value == "Break":
                status_cell.fill = red_fill
                break_cell.fill = yellow_fill
                break_cell.font = Font(bold=True)

        # Format money columns
        money_columns = [
            "opening_cash_balance",
            "repo_cash_movement",
            "collateral_margin_movement",
            "interest_movement",
            "ending_cash_balance",
            "expected_ending_cash_balance",
            "cash_break_amount",
        ]

        for col_name in money_columns:
            if col_name in cash.columns:
                col_idx = list(cash.columns).index(col_name) + 1
                for row in range(2, len(cash) + 2):
                    cash_sheet.cell(row=row, column=col_idx).number_format = '#,##0.00'

    print(f"Done. Cash reconciliation report created here: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()