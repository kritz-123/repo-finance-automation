# Script to match repo trades to broker statements
import pandas as pd
from pathlib import Path
from openpyxl.styles import PatternFill
from openpyxl import load_workbook


BASE_DIR = Path(__file__).resolve().parent.parent

REPO_FILE = BASE_DIR / "data" / "input" / "repo_trades.xlsx"
BROKER_FILE = BASE_DIR / "data" / "input" / "broker_statements.xlsx"
OUTPUT_FILE = BASE_DIR / "data" / "output" / "repo_broker_break_report.xlsx"


def clean_column_names(df):
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
        .str.replace("%", "pct")
    )
    return df


def load_files():
    repo = pd.read_excel(REPO_FILE)
    broker = pd.read_excel(BROKER_FILE)

    repo = clean_column_names(repo)
    broker = clean_column_names(broker)

    return repo, broker


def match_and_flag_breaks(repo, broker):
    matched = repo.merge(
        broker,
        on=["trade_id", "cusip"],
        how="outer",
        suffixes=("_repo", "_broker"),
        indicator=True
    )

    matched["match_status_final"] = "Matched"
    matched["break_type_final"] = "No Break"

    # Missing records
    matched.loc[matched["_merge"] == "left_only", "match_status_final"] = "Break"
    matched.loc[matched["_merge"] == "left_only", "break_type_final"] = "Missing in Broker Statement"

    matched.loc[matched["_merge"] == "right_only", "match_status_final"] = "Break"
    matched.loc[matched["_merge"] == "right_only", "break_type_final"] = "Missing in Repo Trades"

    # Difference calculations
    matched["notional_difference"] = matched["notional_amount"] - matched["reported_notional"]
    matched["repo_rate_difference"] = matched["repo_rate"] - matched["reported_repo_rate"]
    matched["haircut_difference"] = matched["haircut_pct"] - matched["reported_haircut_pct"]
    matched["interest_difference"] = matched["interest_accrued"] - matched["reported_interest"]
    matched["collateral_difference"] = matched["collateral_market_value"] - matched["broker_collateral_value"]

    # Flag breaks
    matched.loc[
        (matched["_merge"] == "both") & (matched["notional_difference"].abs() > 1),
        ["match_status_final", "break_type_final"]
    ] = ["Break", "Notional Break"]

    matched.loc[
        (matched["_merge"] == "both") & (matched["repo_rate_difference"].abs() > 0.0001),
        ["match_status_final", "break_type_final"]
    ] = ["Break", "Repo Rate Break"]

    matched.loc[
        (matched["_merge"] == "both") & (matched["haircut_difference"].abs() > 0.01),
        ["match_status_final", "break_type_final"]
    ] = ["Break", "Haircut Break"]

    matched.loc[
        (matched["_merge"] == "both") & (matched["interest_difference"].abs() > 1),
        ["match_status_final", "break_type_final"]
    ] = ["Break", "Interest Break"]

    matched.loc[
        (matched["_merge"] == "both") & (matched["collateral_difference"].abs() > 1),
        ["match_status_final", "break_type_final"]
    ] = ["Break", "Collateral Value Break"]

    matched["break_amount"] = matched[
        [
            "notional_difference",
            "interest_difference",
            "collateral_difference"
        ]
    ].abs().max(axis=1)

    return matched


def create_break_report(matched):
    report = pd.DataFrame()

    report["Trade ID"] = matched["trade_id"]
    report["CUSIP"] = matched["cusip"]

    report["Counterparty"] = matched["counterparty_repo"].combine_first(
        matched["counterparty_broker"]
    )

    report["Broker Code"] = matched["broker_code_repo"].combine_first(
        matched["broker_code_broker"]
    )

    report["Currency"] = matched["currency"]

    report["Repo Notional Amount"] = matched["notional_amount"]
    report["Broker Reported Notional"] = matched["reported_notional"]
    report["Notional Difference"] = matched["notional_difference"]

    report["Repo Rate"] = matched["repo_rate"]
    report["Broker Reported Repo Rate"] = matched["reported_repo_rate"]
    report["Repo Rate Difference"] = matched["repo_rate_difference"]

    report["Repo Haircut Pct"] = matched["haircut_pct"]
    report["Broker Reported Haircut Pct"] = matched["reported_haircut_pct"]
    report["Haircut Difference"] = matched["haircut_difference"]

    report["Repo Interest Accrued"] = matched["interest_accrued"]
    report["Broker Reported Interest"] = matched["reported_interest"]
    report["Interest Difference"] = matched["interest_difference"]

    report["Repo Collateral Market Value"] = matched["collateral_market_value"]
    report["Broker Collateral Value"] = matched["broker_collateral_value"]
    report["Collateral Difference"] = matched["collateral_difference"]

    report["Match Status"] = matched["match_status_final"]
    report["Break Type"] = matched["break_type_final"]
    report["Break Amount"] = matched["break_amount"]

    return report


def create_summary(report):
    summary = (
        report
        .groupby(["Match Status", "Break Type"])
        .size()
        .reset_index(name="Record Count")
        .sort_values(by="Record Count", ascending=False)
    )

    return summary


def save_excel_report(report, summary):
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        report.to_excel(writer, sheet_name="Break Details", index=False)

    apply_colors()


def apply_colors():
    workbook = load_workbook(OUTPUT_FILE)
    sheet = workbook["Break Details"]

    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

    header = [cell.value for cell in sheet[1]]
    match_status_col = header.index("Match Status") + 1
    break_type_col = header.index("Break Type") + 1

    for row in range(2, sheet.max_row + 1):
        match_status = sheet.cell(row=row, column=match_status_col).value
        break_type = sheet.cell(row=row, column=break_type_col).value

        if match_status == "Matched":
            fill = green_fill
        elif "Missing" in str(break_type):
            fill = yellow_fill
        else:
            fill = red_fill

        for col in range(1, sheet.max_column + 1):
            sheet.cell(row=row, column=col).fill = fill

    workbook.save(OUTPUT_FILE)


def main():
    print("Step 1: Loading repo trades and broker statements...")
    repo, broker = load_files()

    print("Step 2: Matching records using Trade ID and CUSIP...")
    matched = match_and_flag_breaks(repo, broker)

    print("Step 3: Creating clean BA break report...")
    report = create_break_report(matched)

    print("Step 4: Creating summary...")
    summary = create_summary(report)

    print("Step 5: Saving Excel report with colors...")
    save_excel_report(report, summary)

    print(f"Done. Report created here: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()