import pandas as pd
from openpyxl import load_workbook

# >>> PODEŠAVANJE <<<
DEFAULT_CURRENT_MONTH = 11  # ako ne proslijediš ništa, koristi se ovo


def load_flowplan_dataframe(file_path: str) -> pd.DataFrame:
    df = pd.read_excel(file_path, sheet_name="V2 2025 budget digital", header=7)

    month_cols_original = [
        "Q1", "Unnamed: 8", "Unnamed: 9",
        "Q2", "Unnamed: 11", "Unnamed: 12",
        "Q3", "Unnamed: 14", "Unnamed: 15",
        "Q4", "Unnamed: 17", "Unnamed: 18",
    ]

    month_names = df.iloc[0][month_cols_original].tolist()
    df = df.iloc[1:].reset_index(drop=True)
    rename_map = dict(zip(month_cols_original, month_names))
    df = df.rename(columns=rename_map)

    return df


def read_budgets_and_buffers(file_path: str):
    wb = load_workbook(file_path, data_only=True)
    ws = wb["V2 2025 budget digital"]

    marcom_ltp = ws["K2"].value or 0
    dm_ltp = ws["Q2"].value or 0
    marcom_buffer = ws["K4"].value or 0
    dm_buffer = ws["Q4"].value or 0

    return marcom_ltp, marcom_buffer, dm_ltp, dm_buffer


def compute_team_stats(ltp: float, buffer: float, ytd_spend: float) -> dict:
    base_limit = ltp - buffer
    over_vs_base = ytd_spend - base_limit

    remaining_ltp = max(ltp - ytd_spend, 0)
    consumed_buffer = max(ytd_spend - ltp, 0)
    remaining_buffer = max(buffer - consumed_buffer, 0)

    ytg_total = max(ltp + buffer - ytd_spend, 0)

    return {
        "ltp": ltp,
        "buffer": buffer,
        "ytd_spend": ytd_spend,
        "base_limit": base_limit,
        "over_vs_base": over_vs_base,
        "remaining_ltp": remaining_ltp,
        "consumed_buffer": consumed_buffer,
        "remaining_buffer": remaining_buffer,
        "ytg_total": ytg_total,
    }


def compute_ytd_by_team(df: pd.DataFrame):
    for col in ["Actual", "Unnamed: 20", "CAMPAIGN", "Media"]:
        if col not in df.columns:
            df[col] = 0

    campaign_rows = df[df["CAMPAIGN"].notna() & df["Media"].isna()]

    marcom_ytd = campaign_rows["Actual"].fillna(0).sum()
    dm_ytd = campaign_rows["Unnamed: 20"].fillna(0).sum()

    return marcom_ytd, dm_ytd


def compute_channel_spend(df: pd.DataFrame, current_month: int) -> pd.DataFrame:
    month_order = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun",
        "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ]
    active_months = month_order[:current_month]
    current_month_name = month_order[current_month - 1]

    channel_rows = df[df["Media"].notna()].copy()

    for m in month_order:
        if m not in channel_rows.columns:
            channel_rows[m] = 0.0

    channel_rows["YTD"] = channel_rows[active_months].fillna(0).apply(
        pd.to_numeric, errors="coerce"
    ).fillna(0).sum(axis=1)

    channel_rows["MONTH"] = (
        pd.to_numeric(channel_rows[current_month_name], errors="coerce")
        .fillna(0)
    )

    per_channel = (
        channel_rows.groupby("Media")[["YTD", "MONTH"]].sum().reset_index()
    )

    return per_channel


def write_automated_summary(
    file_path: str,
    marcom_stats: dict,
    dm_stats: dict,
    per_channel: pd.DataFrame,
    current_month: int,
) -> str:
    from openpyxl import load_workbook

    wb = load_workbook(file_path)

    if "Automated Summary" in wb.sheetnames:
        ws_old = wb["Automated Summary"]
        wb.remove(ws_old)

    ws = wb.create_sheet("Automated Summary")

    ws["A1"] = "Team"
    ws["B1"] = "LTP"
    ws["C1"] = "Buffer"
    ws["D1"] = "YTD Spend"
    ws["E1"] = "Base limit (LTP - buffer)"
    ws["F1"] = "Over/(under) vs base"
    ws["G1"] = "Remaining LTP"
    ws["H1"] = "Consumed buffer"
    ws["I1"] = "Remaining buffer"
    ws["J1"] = "YTG total (LTP + buffer - YTD)"

    def write_team_row(row: int, name: str, stats: dict):
        ws[f"A{row}"] = name
        ws[f"B{row}"] = stats["ltp"]
        ws[f"C{row}"] = stats["buffer"]
        ws[f"D{row}"] = stats["ytd_spend"]
        ws[f"E{row}"] = stats["base_limit"]
        ws[f"F{row}"] = stats["over_vs_base"]
        ws[f"G{row}"] = stats["remaining_ltp"]
        ws[f"H{row}"] = stats["consumed_buffer"]
        ws[f"I{row}"] = stats["remaining_buffer"]
        ws[f"J{row}"] = stats["ytg_total"]

    write_team_row(2, "MarCom", marcom_stats)
    write_team_row(3, "Digital Marketing", dm_stats)

    ws["A5"] = f"Channel spend"
    ws["A6"] = "Channel"
    ws["B6"] = "Spend YTD"
    ws["C6"] = "Spend current month"

    row = 7
    for _, rec in per_channel.sort_values("Media").iterrows():
        ws[f"A{row}"] = rec["Media"]
        ws[f"B{row}"] = float(rec["YTD"])
        ws[f"C{row}"] = float(rec["MONTH"])
        row += 1

    out_path = file_path.replace(".xlsx", "_automated.xlsx")
    wb.save(out_path)
    return out_path


def run_automation(input_path: str, current_month: int = DEFAULT_CURRENT_MONTH) -> str:
    """
    Glavna funkcija:
    - prima putanju do ulaznog fajla
    - vrati putanju do output fajla ( *_automated.xlsx )
    """
    df = load_flowplan_dataframe(input_path)
    marcom_ltp, marcom_buffer, dm_ltp, dm_buffer = read_budgets_and_buffers(input_path)
    marcom_ytd, dm_ytd = compute_ytd_by_team(df)

    marcom_stats = compute_team_stats(marcom_ltp, marcom_buffer, marcom_ytd)
    dm_stats = compute_team_stats(dm_ltp, dm_buffer, dm_ytd)

    per_channel = compute_channel_spend(df, current_month)

    out_file = write_automated_summary(
        input_path, marcom_stats, dm_stats, per_channel, current_month
    )

    return out_file


if __name__ == "__main__":
    # ručno pokretanje iz terminala
    path = "2025 Digital budget flowplan.xlsx"
    print("Generating...")
    out = run_automation(path, DEFAULT_CURRENT_MONTH)
    print("Gotovo:", out)
