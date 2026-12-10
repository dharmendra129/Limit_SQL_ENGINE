import os
import argparse
import json
import time
from datetime import datetime
from pathlib import Path
import requests
from openpyxl import load_workbook

# Usage:
#   python .\11_api_payload_parameter_v3.py "D:\path\to\file.xlsx" dev
#   python .\11_api_payload_parameter_v3.py "D:\path\to\file.xlsx" uat
#   python .\11_api_payload_parameter_v3.py "D:\path\to\file.xlsx" prod
#
# The response file is created next to the input file:
#   D:\path\to\file.xlsx -> D:\path\to\file_response.xlsx

OUTPUT_PATH = r"D:\PycharmProjects_2026\Limit_SQL_ENGINE\ECLMS_LIMIT_PAYLOAD_GENERATOR\OUTPUT\payload.json"
os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
STATUS_COL = 6      # column F

RESPONSE_COL = 7    # column G

# Fill in the uat / prod values (the "PASTE_..." placeholders) before using them.
ENVIRONMENTS = {
    "dev": {
        "create_request_url": "https://eclms-limit-dapi.fermion.in/api/v1/limit-api/create-request",
        "update_limit_url": "https://eclms-limit-dapi.fermion.in/api/v1/limit-api/update-limit/fetch-update-limit",
        "api_body": {
            "clientId": "3hKBXfrO-20260112132709627",
            "publicKeyPath": "/var/www/java_project/unity_eclms/fer-limit-dev/limit-api-client-keys/ttCBKPeb-20260129103225368/client_cert.cer",
        },
    },
    "uat": {
        "create_request_url": "https://eclmsuatapi.unitybank.co.in/api/v1/limit-api/create-request",
        "update_limit_url": "https://eclmsuatapi.unitybank.co.in/api/v1/limit-api/update-limit/fetch-update-limit",
        "api_body": {
            "clientId": "al20IfKo-20260529065628171",
            "publicKeyPath": "/data/www/enc_keys/limit-api-client-keys/al20IfKo-20260529065628171/client_cert.cer",
        },
    },
    "prod": {
        "create_request_url": "https://eclmsapi.unitybank.co.in/api/v1/limit-api/create-request",
        "update_limit_url": "https://eclmsapi.unitybank.co.in/api/v1/limit-api/update-limit/fetch-update-limit",
        "api_body": {
            "clientId": "lwHFeEi0-20260728144006783",
            "publicKeyPath": "/data/www/enc_keys/limit-api-client-keys/lwHFeEi0-20260728144006783/client_cert.cer",
        },
    },
}


def get_config(env):
    """Return the config of the chosen environment (stops if it is not filled in yet)."""
    config = ENVIRONMENTS[env]
    values = [config["create_request_url"], config["update_limit_url"], *config["api_body"].values()]
    if any(str(value).startswith("PASTE_") for value in values):
        raise SystemExit(f"Config for '{env}' is not filled in yet. Edit ENVIRONMENTS in the script.")
    return config


def get_reference_details():
    """Generate a unique reference stamp (down to microseconds) and the request datetime."""
    now = datetime.now()
    return now.strftime("%d%m%Y%H%M%S%f"), now.strftime("%d-%m-%Y:%H:%M:%S")


def format_value(value):
    """Convert Excel numeric values to clean strings."""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def parse_amount(value, ucic=""):
    """Handles 100, 100.5, '1,000', '1,000.50', ' 100 '."""
    if value is None or str(value).strip() == "":
        raise ValueError(f"Requested Amount is empty for UCIC {ucic}")
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        number = float(str(value).replace(",", "").strip())
    return int(number) if number.is_integer() else number


def read_excel(excel_path):
    """Step 1: read Excel. Returns identifiers and the Excel row number of each one."""
    ws = load_workbook(excel_path, data_only=True).active
    ref_stamp, ref_datetime = get_reference_details()
    identifiers = []
    row_numbers = []

    for row_no, (ucic, cif, limit_id, txn_type, amount) in enumerate(
        ws.iter_rows(min_row=2, max_col=5, values_only=True), start=2
    ):
        if ucic is None:
            continue

        identifiers.append({
            "ucic": format_value(ucic),
            "cif": format_value(cif),
            "limitId": format_value(limit_id),
            "txnMode": "Auth",
            "txnType": format_value(txn_type),
            "requestedAmount": parse_amount(amount, ucic),
            "txnRefNo": f"BANK_UAT_{ref_stamp}_{len(identifiers) + 1}",
            "txnRefDateTime": ref_datetime,
            "action": "inf",
        })
        row_numbers.append(row_no)

    return identifiers, row_numbers


def call_create_request(config):
    """Step 2: call the API and return its response."""
    response = requests.post(config["create_request_url"], json=config["api_body"], timeout=240)
    print("response", response)
    if not response.ok:
        raise RuntimeError(f"create-request failed {response.status_code}: {response.text}")
    return response.json()


def build_payload(identifiers, api_data):
    """Step 3: add API data (reqrn, date) to the payload."""
    return {
        "reqrn": api_data["reqrn"],
        "sourceId": "LOS1",
        "date": api_data["date"],
        "identifier": identifiers,
    }


def save_json(data, output_path):
    with open(output_path, "w", encoding="utf-8") as file:
        json.dump(data, file, indent=4)
    print(f"Saved to {output_path}")


def _clean_float(text):
    """100000.00 -> 100000 (keeps real decimals like 12.5)."""
    number = float(text)
    return int(number) if number.is_integer() else number


def call_update_limit(payload, api_data, config):
    """Step 4: send payload.json data to the update-limit API."""
    headers = {
        "x-eclms-client-id": api_data["clientId"],
        "x-eclms-checksum": api_data["checksum"],
        "x-eclms-timestamp": api_data["date"],
        "Content-Type": "application/json",
    }
    time.sleep(0.5)
    response = requests.post(config["update_limit_url"], headers=headers, json=payload, timeout=240)
    print(f"Update limit status: {response.status_code}")
    print(response.text)
    try:
        return json.loads(response.text, parse_float=_clean_float)
    except ValueError:
        raise RuntimeError(f"update-limit failed {response.status_code}: {response.text[:2000]}")


def map_response_to_rows(identifiers, row_numbers, limits):
    """
    Step 5: match every response record to its Excel row.
    The API answers in the same order as the request, so record N belongs to row N.
    Success records also carry UCIC/CIF/limitId, which we use to double check the match.
    Error records (e.g. "No application found") only have a message, so position is the only link.
    Returns {excel_row: (status, response_dict_or_text)}.
    """
    if len(limits) != len(identifiers):
        print(f"Warning: sent {len(identifiers)} records but got {len(limits)} back")

    results = {}
    for ident, row_no, limit in zip(identifiers, row_numbers, limits):
        if "ucic" in limit:
            sent_key = (ident["ucic"], ident["cif"], ident["limitId"])
            got_key = (format_value(limit["ucic"]), format_value(limit.get("cif")), format_value(limit.get("limitId")))
            if sent_key != got_key:
                print(f"Warning: row {row_no} sent {sent_key} but response has {got_key}")

        status = "success" if limit.get("action") == "COMPLETED" else "fail"
        results[row_no] = (status, limit)

    for row_no in row_numbers:           # rows that got no response record
        results.setdefault(row_no, ("fail", "No response received for this row"))
    return results


def save_response_excel(source_path, output_path, results):
    """Step 6: copy the Excel and add Status + Response columns (original file is untouched)."""
    wb = load_workbook(source_path)
    ws = wb.active
    ws.cell(row=1, column=STATUS_COL, value="Status")
    ws.cell(row=1, column=RESPONSE_COL, value="Response")

    for row_no, (status, response) in results.items():
        text = response if isinstance(response, str) else json.dumps(response, indent=2)
        text = text[:32000]   # Excel cell limit is 32767 characters
        ws.cell(row=row_no, column=STATUS_COL, value=status)
        ws.cell(row=row_no, column=RESPONSE_COL, value=text)

    wb.save(output_path)
    print(f"Saved to {output_path}")


def main(excel_path, env="dev"):
    excel_path = str(Path(excel_path))
    if not Path(excel_path).is_file():
        raise SystemExit(f"Excel file not found: {excel_path}")

    # e.g. "...\11 API Payload Parameter.xlsx" -> "...\11 API Payload Parameter_response.xlsx"
    response_excel_path = str(Path(excel_path).with_name(Path(excel_path).stem + "_response.xlsx"))

    config = get_config(env)
    print(f"Environment: {env}")
    print(f"Excel file: {excel_path}")
    identifiers, row_numbers = read_excel(excel_path)
    print(f"Read {len(identifiers)} records from Excel")
    if not identifiers:
        raise SystemExit("No data rows found in Excel (only header?). Add rows and run again.")

    try:
        api_data = call_create_request(config)
        print(f"API reqrn: {api_data['reqrn']}")

        payload = build_payload(identifiers, api_data)
        save_json(payload, OUTPUT_PATH)
        print(json.dumps(payload, indent=4))

        result = call_update_limit(payload, api_data, config)
        print("resulttttttt", result)
        limits = [limit for item in result.get("response", []) for limit in item.get("limits", [])]
        print("limitttt", limits)

        if limits:
            results = map_response_to_rows(identifiers, row_numbers, limits)
        else:
            # whole request rejected (e.g. EX01 payload mismatch): put the API's error on every row
            print("No limits in response, writing the API error to every row")
            results = {row_no: ("fail", result) for row_no in row_numbers}
    except Exception as error:      # any failure ends up in the Excel instead of a crash
        print(f"Error: {error}")
        results = {row_no: ("fail", f"{type(error).__name__}: {error}") for row_no in row_numbers}

    save_response_excel(excel_path, response_excel_path, results)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "excel_path",
        help="Full path of the input Excel file (use quotes if it has spaces)"
    )
    parser.add_argument(
        "env",
        choices=["dev", "uat", "prod"],
        help="Environment is required: dev, uat, or prod"
    )
    args = parser.parse_args()
    main(args.excel_path, args.env)
