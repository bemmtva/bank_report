import re
import pandas as pd
from pathlib import Path
from loguru import logger


RPA_FILE     = Path("RPA/RpaBank_report.txt")
PINDODO_FILE = Path("PINDODO/Pindodo_report.txt")
OUT_RPA      = Path("output_rpabank.xlsx")
OUT_PINDODO  = Path("output_pindodo.xlsx")
OUT_RESULT = Path("result.xlsx")


def parse_rpa(filepath: Path) -> pd.DataFrame:
    logger.info(f"Parsing RpaBank report: {filepath}")
    rows = []

    with open(filepath, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue

            parts = line.split()


            if len(parts) < 5:
                logger.warning(f"Skipping irrelevant lines: {line}")
                continue

            number      = parts[0]
            index       = parts[1]
            raw_dt_txn  = parts[2]
            raw_amt_cur_card = parts[3]
            terminal_id = parts[4]

            dt_match = re.match(r"^(\d{8})id(.+)$", raw_dt_txn)
            if not dt_match:
                logger.warning(f"Cannot parse datetime+txnid: {raw_dt_txn}")
                continue
            local_datetime   = dt_match.group(1)
            transaction_id   = dt_match.group(2)

            amt_match = re.match(r"^([\d.]+)([A-Z]{3})(\d+)$", raw_amt_cur_card)
            if not amt_match:
                logger.warning(f"Cannot parse amount+currency+card: {raw_amt_cur_card}")
                continue
            amount      = float(amt_match.group(1))
            currency    = amt_match.group(2)
            card_number = amt_match.group(3)

            rows.append({
                "Number":             number,
                "Index":              index,
                "Local DateTime":     local_datetime,
                "Transaction ID":     transaction_id,
                "Transaction Amount": amount,
                "Currency":           currency,
                "Card Number":        card_number,
                "Terminal ID":        terminal_id,
            })

    df = pd.DataFrame(rows)
    logger.success(f"RpaBank parsed: {len(df)} rows")
    return df

def parse_pindodo(filepath: Path) -> pd.DataFrame:
    logger.info(f"Parsing Pindodo report: {filepath}")
    records = []
    current = {}
    pending_key = None

   
    with open(filepath, encoding="utf-8") as f:
        for line in f:
            stripped = line.strip()

    with open(filepath, encoding="utf-8") as f:
        for line in f:
            stripped = line.strip()

            if not stripped:
                continue
            if stripped.startswith("-"):
                if current:
                    records.append(current)
                    current = {}
                pending_key = None
                continue
            if re.match(r"^Total", stripped):
                continue
            if re.match(r"^\d{4}-\d{2}-\d{2},", stripped):
                continue
            if "Description" in stripped and "Value" in stripped:
                continue

            parts = re.split(r"\s{2,}", stripped, maxsplit=1)


            if stripped.startswith("Electronic Commerce Security Level Indica"):
                current["Electronic Commerce Security Level Indicator"] = stripped.split()[-1]
                continue

            if len(parts) == 2:
                key, value = parts[0].strip(), parts[1].strip()
                current[key] = value

            elif len(parts) == 1:
                continue
    if current:
        records.append(current)



    df = pd.DataFrame(records)
    logger.success(f"Pindodo parsed: {len(df)} rows")
    return df

def result(rpa: pd.DataFrame, pindodo: pd.DataFrame) -> dict:
    logger.info("Starting the work :)")

    rpa = rpa.copy()
    pindodo = pindodo.copy()

    rpa["_date"]     = pd.to_datetime(rpa["Local DateTime"], format="%Y%m%d").dt.date
    pindodo["_date"] = pd.to_datetime(pindodo["Transaction Date"]).dt.date

    rpa["_amount"]     = rpa["Transaction Amount"].astype(float)
    pindodo["_amount"] = pindodo["Transaction Amount"].astype(float)

    rpa["_currency"]     = rpa["Currency"].str.strip().str.upper()
    pindodo["_currency"] = pindodo["Transaction Currency"].str.strip().str.upper()

    rpa["_card"]     = rpa["Card Number"].str.strip()
    pindodo["_card"] = pindodo["Retrieval Reference Number"].str.strip()

    rpa["_terminal"]     = rpa["Terminal ID"].str.strip()
    pindodo["_terminal"] = pindodo["Card Acceptor Terminal ID"].str.strip()

    rpa["_key"]     = (rpa["_date"].astype(str) + "|" +
                       rpa["_amount"].astype(str) + "|" +
                       rpa["_currency"] + "|" +
                       rpa["_card"] + "|" +
                       rpa["_terminal"])

    pindodo["_key"] = (pindodo["_date"].astype(str) + "|" +
                       pindodo["_amount"].astype(str) + "|" +
                       pindodo["_currency"] + "|" +
                       pindodo["_card"] + "|" +
                       pindodo["_terminal"])

    rpa_keys     = set(rpa["_key"])
    pindodo_keys = set(pindodo["_key"])

    matched_keys    = rpa_keys & pindodo_keys
    rpa_only_keys   = rpa_keys - pindodo_keys
    pindodo_only_keys = pindodo_keys - rpa_keys

    drop_cols_rpa     = ["_date","_amount","_currency","_card","_terminal","_key"]
    drop_cols_pindodo = drop_cols_rpa

    successful  = rpa[rpa["_key"].isin(matched_keys)].drop(columns=drop_cols_rpa)
    rpa_fail    = rpa[rpa["_key"].isin(rpa_only_keys)].drop(columns=drop_cols_rpa)
    pindodo_fail = pindodo[pindodo["_key"].isin(pindodo_only_keys)].drop(columns=drop_cols_pindodo)

    logger.success(f"Matched: {len(successful)} | RpaBank only: {len(rpa_fail)} | Pindodo only: {len(pindodo_fail)}")
    return {
        "Успешные":            successful,
        "RpaBank_неуспешные":  rpa_fail,
        "Pindodo_неуспешные":  pindodo_fail,
    }


def main():
    logger.add("app.log", rotation="1 MB", encoding="utf-8")

    rpa_df     = parse_rpa(RPA_FILE)
    pindodo_df = parse_pindodo(PINDODO_FILE)

    rpa_df.to_excel(OUT_RPA, index=False)
    logger.info(f"RPA excel file was saved as: {OUT_RPA}")

    pindodo_df.to_excel(OUT_PINDODO, index=False)
    logger.info(f"Pindodo excel file was saves as: {OUT_PINDODO}")

    sheets = result(rpa_df, pindodo_df)
    with pd.ExcelWriter(OUT_RESULT, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    logger.info(f"Итоговая работа сохранена как: {OUT_RESULT}")


if __name__ == "__main__":
    main()

