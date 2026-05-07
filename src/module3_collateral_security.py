from pathlib import Path
import pandas as pd
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent.parent

COLLATERAL_FILE = BASE_DIR / "data" / "input" / "collateral_positions.xlsx"
SECURITY_FILE = BASE_DIR / "data" / "input" / "security_master.xlsx"
OUTPUT_FILE = BASE_DIR / "data" / "output" / "collateral_excess_shortfall_report.xlsx"


def clean_column_names(df):
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
        .str.replace("-", "_")
        .str.replace("/", "_")
    )
    return df


def format_excel_sheet(sheet, df):
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    header_fill = PatternFill(start_color="D9EAF7", end_color="D9EAF7", fill_type="solid")
    header_font = Font(bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for col_idx, column_name in enumerate(df.columns, start=1):
        max_length = max(df[column_name].astype(str).map(len).max(), len(column_name))
        sheet.column_dimensions[get_column_letter(col_idx)].width = min(max_length + 3, 35)


def main():
    print("Step 1: Loading input files...")

    collateral = pd.read_excel(COLLATERAL_FILE)
    security = pd.read_excel(SECURITY_FILE)

    collateral = clean_column_names(collateral)
    security = clean_column_names(security)

    required_collateral_cols = [
        "position_id",
        "as_of_date",
        "fund",
        "custodian",
        "cusip",
        "security_description",
        "collateral_type",
        "quantity",
        "market_price",
        "market_value",
        "pledged_to_counterparty",
        "linked_trade_id",
        "eligibility_status",
        "margin_requirement",
        "excess_shortfall",
    ]

    required_security_cols = [
        "cusip",
        "security_description",
        "collateral_type",
        "issuer",
        "rating",
        "coupon",
        "maturity_date",
        "currency",
        "market_price",
        "duration",
    ]

    missing_collateral_cols = [
        col for col in required_collateral_cols if col not in collateral.columns
    ]

    missing_security_cols = [
        col for col in required_security_cols if col not in security.columns
    ]

    if missing_collateral_cols:
        raise ValueError(f"Missing columns in collateral_positions.xlsx: {missing_collateral_cols}")

    if missing_security_cols:
        raise ValueError(f"Missing columns in security_master.xlsx: {missing_security_cols}")

    print("Step 2: Joining collateral positions with security master...")

    security_lookup = security[
        [
            "cusip",
            "issuer",
            "rating",
            "coupon",
            "maturity_date",
            "currency",
            "duration",
            "market_price",
        ]
    ].copy()

    report = collateral.merge(
        security_lookup,
        on="cusip",
        how="left",
        suffixes=("", "_security_master")
    )

    print("Step 3: Calculating excess/shortfall...")

    report["calculated_excess_shortfall"] = (
        report["market_value"] - report["margin_requirement"]
    )

    report["collateral_status"] = report["calculated_excess_shortfall"].apply(
        lambda x: "Excess" if x > 0 else "Shortfall" if x < 0 else "Fully Covered"
    )

    report["security_master_match_status"] = report["issuer"].apply(
        lambda x: "Matched" if pd.notna(x) else "Missing in Security Master"
    )

    print("Step 4: Creating summaries...")

    status_summary = report.groupby("collateral_status").agg(
        record_count=("position_id", "count"),
        total_market_value=("market_value", "sum"),
        total_margin_requirement=("margin_requirement", "sum"),
        total_excess_shortfall=("calculated_excess_shortfall", "sum")
    ).reset_index()

    fund_summary = report.groupby(["fund", "pledged_to_counterparty"]).agg(
        record_count=("position_id", "count"),
        total_market_value=("market_value", "sum"),
        total_margin_requirement=("margin_requirement", "sum"),
        total_excess_shortfall=("calculated_excess_shortfall", "sum")
    ).reset_index()

    match_summary = report.groupby("security_master_match_status").agg(
        record_count=("position_id", "count")
    ).reset_index()

    print("Step 5: Saving formatted Excel report...")

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="Collateral Report", index=False)
        status_summary.to_excel(writer, sheet_name="Status Summary", index=False)
        fund_summary.to_excel(writer, sheet_name="Fund Summary", index=False)
        match_summary.to_excel(writer, sheet_name="Match Summary", index=False)

        report_sheet = writer.sheets["Collateral Report"]
        status_sheet = writer.sheets["Status Summary"]
        fund_sheet = writer.sheets["Fund Summary"]
        match_sheet = writer.sheets["Match Summary"]

        format_excel_sheet(report_sheet, report)
        format_excel_sheet(status_sheet, status_summary)
        format_excel_sheet(fund_sheet, fund_summary)
        format_excel_sheet(match_sheet, match_summary)

        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

        status_col_idx = list(report.columns).index("collateral_status") + 1
        excess_col_idx = list(report.columns).index("calculated_excess_shortfall") + 1
        match_col_idx = list(report.columns).index("security_master_match_status") + 1

        for row in range(2, len(report) + 2):
            status_cell = report_sheet.cell(row=row, column=status_col_idx)
            excess_cell = report_sheet.cell(row=row, column=excess_col_idx)
            match_cell = report_sheet.cell(row=row, column=match_col_idx)

            if status_cell.value == "Excess":
                status_cell.fill = green_fill

            elif status_cell.value == "Shortfall":
                status_cell.fill = red_fill
                excess_cell.fill = yellow_fill
                excess_cell.font = Font(bold=True)

            if match_cell.value == "Missing in Security Master":
                match_cell.fill = red_fill
                match_cell.font = Font(bold=True)

        money_columns = [
            "market_price",
            "market_value",
            "margin_requirement",
            "excess_shortfall",
            "calculated_excess_shortfall",
            "market_price_security_master",
        ]

        for col_name in money_columns:
            if col_name in report.columns:
                col_idx = list(report.columns).index(col_name) + 1
                for row in range(2, len(report) + 2):
                    report_sheet.cell(row=row, column=col_idx).number_format = '#,##0.00'

    print(f"Done. Collateral excess/shortfall report created here: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()