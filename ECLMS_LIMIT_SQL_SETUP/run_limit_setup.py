import os
import sys
import subprocess
from pathlib import Path
from dotenv import load_dotenv
# Project directory
BASE_DIR = Path(__file__).resolve().parent

# Load environment variables
load_dotenv(BASE_DIR / ".env", override=True)

# Input files
EXCEL_FILE = Path(
    # r"D:\ECLMS_LIMIT_data\02-11-2026ECLMS_APPLICANT_LIMIT_DETAILS_V3 _198 (1) 2.xlsx"
    r"D:\ECLMS_LIMIT_data\Copy of 05-12-2026ECLMS_APPLICANT_LIMIT_DETAILS_Multilimit_updated - FINAL (2).xlsx"
)

CSV_FILE = Path(
    r"C:\Users\User\Downloads\ECLMS LIMIT\master_key_dump202621202_bank_uat.csv"
)
# Create OUTPUT directory if it doesn't exist
OUTPUT_DIR = BASE_DIR / "OUTPUT"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# SQL output file and processing script
SQL_FILE = OUTPUT_DIR / "do_sql.sql"
SCRIPT_FILE = BASE_DIR / "limit_setup_do_sql_v4_updated.py"

# AES key
# AES_KEY = os.getenv("AES_KEY")
AES_KEY = "ec$lms#Fer&@3$32"
# Expected output files
OUTPUT_FILES = [
    SQL_FILE,
    OUTPUT_DIR / "do_sql_errors.csv",
    OUTPUT_DIR / "do_sql_report.txt",
    OUTPUT_DIR / "do_sql_release.json"
]

# Validate input files only
for file_path in [EXCEL_FILE, CSV_FILE, SCRIPT_FILE]:
    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

if not AES_KEY:
    raise ValueError("AES_KEY is missing from .env file")

# Command
command = [
    sys.executable,
    str(SCRIPT_FILE),
    str(EXCEL_FILE),
    str(CSV_FILE),
    str(SQL_FILE),
    "--aes-key",
    AES_KEY
]

print("=" * 60)
print("Starting Limit Setup Processing")
print("=" * 60)

# Execute processing script
result = subprocess.run(command, cwd=BASE_DIR)

if result.returncode == 0:
    print("\nProcessing completed successfully.")

    print("\nGenerated Output Files:")
    for file_path in OUTPUT_FILES:
        if file_path.exists():
            print(f"[OK] {file_path}")
        else:
            print(f"[MISSING] {file_path}")

else:
    print(f"\nProcessing failed. Exit code: {result.returncode}")