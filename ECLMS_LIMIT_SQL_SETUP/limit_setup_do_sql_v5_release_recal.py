#!/usr/bin/env python3
"""
ECLMS Limit Setup -> DO_SQL generator (PostgreSQL DO blocks).

A standalone port of the "Limit_Setup_SQL_v2_BANKUAT_WORKING_1500_engine" workbook:
the SQL_* sheets, the Control gate and the DO_build / DO_SQL assembly. Same input,
same rules, same text, without Excel.

    python limit_setup_do_sql.py APPLICANT_LIMIT_DETAILS.xlsx master_key_dump.csv do_sql.sql

Inputs
  1. Applicant workbook with the data sheets (General Details, Customer Details,
     Customer Limit(s), Parent Limit, Txn / Transaction Limit, RM Details, Fee Details,
     Guarantor Details). Sheets and columns are found by name / header text, never by
     position, so the original template (incl. typo'd names like "Genral Details",
     "Trasnaction Limit ", "RM Dtails") and the engine layout both work.
  2. Master keys: a CSV field_name,label_name,stored_id, OR an engine workbook / .xlsx whose
     'Master Keys' sheet has Field / Label / Id columns (e.g. SQL_engine_198_working_FER_UAT.xlsx).
     Use the master key of the environment you load into: FER UAT and Bank UAT ids differ.

Outputs
  do_sql.sql            one DO block per proposal = one transaction (column A of DO_SQL)
  do_pgsql.pgsql        the same DO blocks as do_sql.sql, written alongside it
  do_sql_errors.csv     Sheet Name, Appl Ref No, Column Name [Excel column], Row Id, Error Type, Error - one row per problem
                        cell. CONTROL rows use the Control sheet's status text; then UNMAPPED master-key
                        values, BAD DATEs, and rows whose Appl Ref No is not in General Details
  do_sql_report.txt     the Control sheet: status per proposal, UNMAPPED / BAD DATE tallies
  do_sql_release.json   {"<APP_REF_NO>": [{"ucic", "limit_sr_no_id", "customer_id", "current_release_amt"}]}
                        one entry per transaction facility inserted into lim_release_scc_facility_details,
                        grouped by Appl Ref No (same proposals as do_sql.sql; {} when --release-mode NONE)

Errors: everything is checked BEFORE do_sql.sql is written. If there are errors the script always asks
  "Create do_sql? (yes/no/force)"
  yes   -> do_sql.sql holds only the proposals with no error of any kind;
  force -> do_sql.sql holds every proposal without a CONTROL error; UNMAPPED / BAD DATE values are
           written as NULL /* UNMAPPED ... */ (as the workbook does);
  no    -> do_sql.sql is not created.
  --yes / --force / --no answer without a prompt (scheduled runs). With no terminal and no flag: no.
  Exit code: 0 = do_sql written, 2 = not written.

Encryption (PAN, GSTN, Aadhaar, Guarantor Contact No; RM email is plain text): the workbook reads these from helper columns
filled by the Office Script (AES/ECB/PKCS7 + Base64). Pass the same key with --aes-key or
the ECLMS_AES_KEY environment variable and the script encrypts in-process. Without a key
the output is identical to the workbook before the Office Script has run
(NULL /* NOT ENCRYPTED ... */). Pre-filled "(Encrypted)" helper columns are used as-is.

Deliberate differences from the workbook (none affect normal data):
  - no row capacity limit (workbook: 1,500 rows, Guarantor 2,000);
  - "*/" inside an UNMAPPED / BAD DATE comment is written as "* /" and the Appl Ref No in the
    RAISE NOTICE line is quote-escaped, so odd data cannot break the SQL;
  - the "Held back manually" (Control!K) and the column-insert check (Control row 17) have
    no equivalent: use --hold REF to hold a proposal back.

Requires: Python 3.9+, openpyxl.
"""
from __future__ import annotations

import argparse
import base64
import csv
import io
import json
import datetime as dt
import os
import re
import shutil
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: pip install openpyxl")

# ============================================================================ configuration
@dataclass
class Config:                       # = Config sheet B2:B14
    maker_id: str = "120"
    maker_name: str = "SYSTEM"
    checker_id: str = "120"
    checker_name: str = "SYSTEM"
    live_from: str = "TODAY"        # TODAY or 'YYYY-MM-DD HH:MM:SS'
    live_to: str = "2099-10-05 00:00:00"
    release_mode: str = "FULL"      # FULL | NONE
    appln_wf_module: str = "lim_release_details"
    appln_status: str = "9"
    current_stage: str = "LVL9"
    current_status_code: str = "release_completed"
    require_parent_limit: str = "N"
    renewal_needs_stage4: str = "Y"

    # derived (Config B17:B22)
    def ts(self): return "now()"
    def frm(self):
        v = self.live_from.strip()
        return "CAST(CURRENT_DATE AS TIMESTAMP)" if v == "" or v.upper() == "TODAY" else f"TIMESTAMP '{self.live_from}'"
    def to(self): return f"TIMESTAMP '{self.live_to}'"
    def awf(self):
        cd = "' || to_char(now(), 'Mon FMDD, YYYY, FMHH12:MI:SS AM') || '"
        return (f"'[{{\"userId\":{self.maker_id},\"userName\":\"{self.maker_name}\",\"awfLevel\":1,\"cdate\":\"{cd}\"}}]'")
    def rel(self): return 1 if self.release_mode.strip().upper() == "FULL" else 0
    @staticmethod
    def cfg_q(v): return "NULL" if v == "" else f"'{v}'"


# ============================================================================ Excel text semantics
NBSP = " "
EXCEL_EPOCH = dt.datetime(1899, 12, 30)


class Cell:
    """A cell value that remembers where it came from (row + logical field), for the error report."""
    __slots__ = ("row", "field", "value")

    def __init__(self, row, field):
        self.row, self.field, self.value = row, field, row[field]


def unwrap(v):
    return (v, v.value) if isinstance(v, Cell) else (None, v)


SHEET_META: dict = {}            # sheet key -> (sheet name, {field: header text})
COL_INDEX: dict = {}             # sheet key -> {field: 0-based column position in the sheet}


def col_letter(i: int) -> str:
    """0-based column position -> Excel column letter (0 -> A, 26 -> AA)."""
    s, n = "", i + 1
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s
MISSING_COLUMNS: list = []       # (sheet name, expected header) - the script's Control row 17


class Errors:
    """Error report rows (sheet, Appl Ref No, column, Excel row, error) + the proposals they block."""

    def __init__(self):
        self.enabled = True
        self.rows: list[tuple] = []
        self.seen: set = set()
        self.bad_refs: set[str] = set()
        self.block_all = False            # = Control!N17 > 0: every proposal is blocked

    def _put(self, rec, ref_key):
        if rec not in self.seen:
            self.seen.add(rec)
            self.rows.append(rec)
        if ref_key is not None:
            self.bad_refs.add(ref_key)

    def add(self, row, field, msg, kind):
        if not self.enabled:
            return
        name, hdrs = SHEET_META.get(row["_s"], (row["_s"], {}))
        col = hdrs.get(field, field) if field else ""
        idx = COL_INDEX.get(row["_s"], {}).get(field)
        if idx is not None:
            col = f"{col} [{col_letter(idx)}]"                 # e.g.  Appl Ref No [A]
        self._put((name, T(row["ref"]), col, row["_row"], msg, kind), T(row["ref"]).upper())

    def add_sheet(self, sheet_name, column, msg, kind="CONTROL"):
        """Sheet-level error (missing column): blocks every proposal, like Control row 17."""
        self._put((sheet_name, "ALL", column, 1, msg, kind), None)
        self.block_all = True


ERRORS = Errors()


def _num_text(x: float) -> str:
    """Excel number -> text as in  x&"" (General, 15 significant digits)."""
    if isinstance(x, int):
        return str(x)
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    s = f"{x:.15g}"
    if "e" in s:
        m, e = s.split("e")
        m = m.rstrip("0").rstrip(".") if "." in m else m
        s = f"{m}E{int(e):+03d}"
    return s


def serial(v) -> float | None:
    if isinstance(v, dt.datetime):
        d = (v - EXCEL_EPOCH)
        return d.days + d.seconds / 86400 + d.microseconds / 86400e6
    if isinstance(v, dt.date):
        return float((dt.datetime(v.year, v.month, v.day) - EXCEL_EPOCH).days)
    return None


def to_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return _num_text(v)
    if isinstance(v, (dt.datetime, dt.date)):
        return _num_text(serial(v))
    if isinstance(v, dt.time):
        return _num_text((v.hour * 3600 + v.minute * 60 + v.second) / 86400)
    return str(v)


_SPACES = re.compile(" {2,}")


def T(v) -> str:
    """TRIM(SUBSTITUTE(v&"", NBSP, " ")) - Excel TRIM squeezes runs of spaces."""
    if isinstance(v, Cell):
        v = v.value
    s = v if type(v) is str else to_text(v)
    if NBSP in s:
        s = s.replace(NBSP, " ")
    if "  " in s:
        s = _SPACES.sub(" ", s)
    return s.strip(" ")


def is_number(v) -> bool:
    return isinstance(v, (int, float, dt.date, dt.datetime)) and not isinstance(v, bool)


def value(v):
    """IFERROR(VALUE(T(v)), None)."""
    if is_number(v):
        return serial(v) if isinstance(v, (dt.date, dt.datetime)) else v
    s = T(v)
    if s == "":
        return None
    s2 = s.replace(",", "").strip()
    pct = s2.endswith("%")
    if pct:
        s2 = s2[:-1].strip()
    neg = s2.startswith("(") and s2.endswith(")")
    if neg:
        s2 = s2[1:-1]
    try:
        x = float(s2)
    except ValueError:
        return None
    if neg:
        x = -x
    if pct:
        x /= 100
    return int(x) if x.is_integer() else x


def text_fmt(x, decimals: int) -> str:
    """TEXT(x, "0.00") / TEXT(x, "0") - half away from zero."""
    d = Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    s = f"{d:.{decimals}f}"
    return s[1:] if s.startswith("-") and float(d) == 0 else s


def esc(s: str) -> str:
    return s.replace("'", "''")


def comment_safe(s: str) -> str:
    return s.replace("*/", "* /")


def Q(v) -> str:
    """Quoted text value, NULL when blank; CR dropped, LF -> chr(10)."""
    s = T(v)
    if s == "":
        return "NULL"
    return "'" + esc(s).replace("\r", "").replace("\n", "' || chr(10) || '") + "'"


def Q_na(v) -> str:
    """nic_code / nic_desc: NULL when blank or NA; only quotes escaped."""
    s = T(v)
    return "NULL" if s == "" or s.upper() == "NA" else "'" + esc(s) + "'"


def NUM(v, decimals: int = 2, blank: str | None = None, err: str | None = None) -> str:
    z = "0" if decimals == 0 else "0." + "0" * decimals
    blank = z if blank is None else blank
    err = z if err is None else err
    if T(v) == "":
        return blank
    x = value(v)
    return err if x is None else text_fmt(x, decimals)


def AMT(v) -> str:
    """Sanction amount exactly as given in the sheet: no rounding, no calculation.
    Empty cell -> NULL (not 0). Text that is not a number -> NULL + error row (BAD AMOUNT)."""
    ctx, raw = unwrap(v)
    s = T(raw)
    if s == "":
        return "NULL"
    x = value(raw)
    if x is None:
        if ctx is not None:
            ERRORS.add(ctx.row, ctx.field, f"BAD AMOUNT: '{s}' is not a number", "BAD AMOUNT")
        return f"NULL /* BAD AMOUNT: {comment_safe(s)} */"
    return to_text(x)


def release_amt(t) -> str:
    """CURRENT_RELEASE_AMT of a txn facility = its sanctioned amount, chosen by is_fungible:
    1 (Yes) -> FUNGIBLE_SANCTIONED_AMT, 2 (No) -> NON_FUNGIBLE_SANC_AMT, anything else -> error.
    Empty sanctioned amount -> NULL (a zero release)."""
    fu = t["FU"]
    if fu == "1":
        return AMT(t.c("fung"))
    if fu == "2":
        return AMT(t.c("nonfung"))
    raise ValueError(f"Appl Ref No {t['A']}, Txn Limit row {t['_row']}: is_fungible must be 1 (Yes) or 2 (No), "
                     f"got '{T(t['is_fung'])}' -> '{fu}'")


def _excel_date(y: int, m: int, d: int) -> dt.date:
    if 0 <= y < 1900:
        y += 1900
    tm = y * 12 + (m - 1)
    y2, m2 = divmod(tm, 12)
    return dt.date(y2, m2 + 1, 1) + dt.timedelta(days=d - 1)


class Tally:
    def __init__(self):
        self.unmapped = Counter()
        self.bad_dates = Counter()


TALLY = Tally()


def DT(v) -> str:
    """Date -> TIMESTAMP 'yyyy-mm-dd 00:00:00'. Text dates are DAY FIRST (or yyyy-mm-dd)."""
    ctx, v = unwrap(v)
    s = T(v)
    if s == "":
        return "NULL"
    if is_number(v):
        sv = serial(v) if isinstance(v, (dt.date, dt.datetime)) else float(v)
        try:
            d = (EXCEL_EPOCH + dt.timedelta(days=int(sv // 1))).date()
            return f"TIMESTAMP '{d:%Y-%m-%d} 00:00:00'"
        except (OverflowError, ValueError):
            pass
    else:
        try:
            u = s.replace("/", "-").replace(".", "-")
            p1 = u.index("-") + 1                       # FIND is 1-based
            p2 = u.index("-", p1) + 1
            month = value(u[p1:p2 - 1])
            if month is None:
                raise ValueError
            if month > 12:
                raise ValueError
            if p1 == 5:
                year, day = value(u[:4]), value(u[p2:p2 + 2])
            else:
                year, day = value(u[p2:p2 + 4]), value(u[:p1 - 1])
            if year is None or day is None:
                raise ValueError
            d = _excel_date(int(year), int(month), int(day))
            if not 1900 <= d.year <= 9999:
                raise ValueError
            return f"TIMESTAMP '{d:%Y-%m-%d} 00:00:00'"
        except (ValueError, OverflowError):
            pass
    TALLY.bad_dates[s] += 1
    if ctx is not None:
        ERRORS.add(ctx.row, ctx.field, f"BAD DATE: '{s}' (use dd-mm-yyyy, yyyy-mm-dd or an Excel date)", "BAD DATE")
    return f"NULL /* BAD DATE: {comment_safe(s)} */"


def DT_or(v, fallback) -> str:
    """IF(T(v)="", DT(fallback), DT(v))."""
    return DT(fallback) if T(v) == "" else DT(v)


# ============================================================================ master keys
class MasterKeys:
    """'Master Keys'!A = field|TRIM(label); VLOOKUP exact, case-insensitive, first row wins."""

    HEAD = {"field": ("fieldname", "field"), "label": ("labelname", "label", "labelvalue", "displayname"),
            "id": ("storedid", "storedvalue", "idcode", "id", "masterid", "value")}

    def __init__(self, path: str):
        self.exact: dict[str, str] = {}
        self.ordered: list[tuple[str, str]] = []
        rows, how = self._read(path)
        fi = li = ii = None
        start = 0
        for n, r in enumerate(rows[:10]):                 # header row: field_name,label_name,stored_id
            h = [re.sub(r"[^a-z]", "", str(c).lower()) for c in r]
            pos = {k: next((i for a in al for i, c in enumerate(h) if c == a or (len(a) > 2 and c.startswith(a))),
                           None) for k, al in self.HEAD.items()}             # "Label (as typed ...)" -> label
            if None not in pos.values():
                fi, li, ii, start = pos["field"], pos["label"], pos["id"], n + 1
                break
        if fi is None:                                    # no header: first three columns
            fi, li, ii = 0, 1, 2
        fields = Counter()
        for r in rows[start:]:
            if len(r) <= max(fi, li, ii):
                continue
            f, lab, sid = to_text(r[fi]).strip(), to_text(r[li]), to_text(r[ii]).strip()
            if not f:
                continue
            key = (f + "|" + re.sub(" +", " ", lab).strip(" ")).upper()
            self.ordered.append((key, sid))
            self.exact.setdefault(key, sid)
            fields[f.upper()] += 1
        first = rows[0] if rows else []
        if not self.ordered or max((len(r) for r in rows[:20]), default=0) < 3:
            sys.exit(f"ERROR: master key file {path} could not be read ({how}).\n"
                     f"  First line seen: {first!r}\n"
                     f"  Expected 3 columns field_name,label_name,stored_id (comma, semicolon, tab or | separated, "
                     f"or an .xlsx with those headers).")
        missing = [f for f in ("proposalType", "limitName", "customerType") if f.upper() not in fields]
        if missing:
            sys.exit(f"ERROR: master key file {path} has no rows for {', '.join(missing)} "
                     f"({len(self.ordered)} rows read, {how}) - wrong file or wrong columns?\n  First line seen: {first!r}")
        self.summary = f"{len(self.ordered)} rows, {len(fields)} fields ({how})"

    @staticmethod
    def _read(path):
        """Rows of the master key file: CSV in UTF-8/UTF-16/Windows/Mac encodings with any common delimiter,
        or an Excel workbook (sheet 'Master Keys' if present, else the first sheet)."""
        if path.lower().endswith((".xlsx", ".xlsm")):
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            name = next((n for n in wb.sheetnames if snorm(n) == "masterkeys"), wb.sheetnames[0])
            rows = [list(r) for r in wb[name].iter_rows(values_only=True) if r and any(v is not None for v in r)]
            wb.close()
            return rows, f"Excel sheet '{name}'"
        raw = open(path, "rb").read()
        if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
            text, enc = raw.decode("utf-16"), "UTF-16"
        else:
            for enc in ("utf-8-sig", "cp1252", "mac_roman"):
                try:
                    text = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
        first = next((ln for ln in text.splitlines() if ln.strip()), "")
        delim = max([",", ";", "\t", "|"], key=first.count)
        rows = [r for r in csv.reader(io.StringIO(text, newline=""), delimiter=delim) if any(c.strip() for c in r)]
        return rows, f"{enc}, delimiter {delim!r}"

    def raw(self, field: str, label_text: str) -> str | None:
        """VLOOKUP(field|label, MK, 4) & "" ; None when not found."""
        key = (field + "|" + label_text).upper()
        if re.search(r"(?<!~)[*?]", key):                     # Excel wildcards
            rx = re.compile("^" + "".join(
                ".*" if c == "*" else "." if c == "?" else re.escape(c)
                for c in re.sub(r"~([*?~])", lambda m: "\0" + m.group(1), key)).replace("\\\0", "") + "$", re.S)
            for k, v in self.ordered:
                if rx.match(k):
                    return v
            return None
        return self.exact.get(key.replace("~*", "*").replace("~?", "?").replace("~~", "~"))

    def _unmapped(self, field, s, default, ctx=None):
        TALLY.unmapped[(field, s)] += 1
        if ctx is not None:
            ERRORS.add(ctx.row, ctx.field, f"UNMAPPED {field}: '{s}' not in master key file", "UNMAPPED")
        return f"{default} /* UNMAPPED {field}: {comment_safe(s)} */"

    def q(self, field, v, tags=None) -> str:
        """Quoted id; NULL when blank; NULL /* UNMAPPED */ when not found or id blank.
        tags=(found_but_blank_tag, not_found_tag) reproduces facilityType1 / facilityType2."""
        ctx, v = unwrap(v)
        s = T(v)
        if s == "":
            return "NULL"
        r = self.raw(field, s)
        if r not in (None, ""):
            return f"'{r}'"
        tag = field if tags is None else tags[0 if r == "" else 1]
        return self._unmapped(tag, s, "NULL", ctx)

    def n(self, field, v, default="NULL") -> str:
        """Unquoted id."""
        ctx, v = unwrap(v)
        s = T(v)
        if s == "":
            return default
        r = self.raw(field, s)
        return r if r not in (None, "") else self._unmapped(field, s, default, ctx)


# ============================================================================ AES (Office Script port)
class Aes:
    """AES-ECB + PKCS#7 + Base64, encrypt only (same as EncryptHelperColumns.ts)."""
    SBOX = bytes.fromhex(
        "637c777bf26b6fc53001672bfed7ab76ca82c97dfa5947f0add4a2af9ca472c0b7fd9326363ff7cc34a5e5f171d8311504c723c31896059a071280e2eb27b27509832c1a1b6e5aa0523bd6b329e32f8453d100ed20fcb15b6acbbe394a4c58cfd0efaafb434d338545f9027f503c9fa851a3408f929d38f5bcb6da2110fff3d2cd0c13ec5f974417c4a77e3d645d197360814fdc222a908846eeb814de5e0bdbe0323a0a4906245cc2d3ac629195e479e7c8376d8dd54ea96c56f4ea657aae08ba78252e1ca6b4c6e8dd741f4bbd8b8a703eb5664803f60e613557b986c11d9ee1f8981169d98e949b1e87e9ce5528df8ca1890dbfe6426841992d0fb054bb16")

    def __init__(self, key: str):
        k = list(key.encode("utf-8"))
        if len(k) not in (16, 24, 32):
            raise ValueError(f"AES key must be 16, 24 or 32 UTF-8 bytes (got {len(k)})")
        self.cache: dict[str, str] = {}
        nk = len(k) // 4
        self.rounds = nk + 6
        w = k[:]
        rcon = 1
        while len(w) < 16 * (self.rounds + 1):
            t = w[-4:]
            if len(w) % len(k) == 0:
                t = [self.SBOX[t[1]] ^ rcon, self.SBOX[t[2]], self.SBOX[t[3]], self.SBOX[t[0]]]
                rcon = self._xt(rcon)
            elif nk > 6 and len(w) % len(k) == 16:
                t = [self.SBOX[b] for b in t]
            w += [w[len(w) - len(k) + i] ^ t[i] for i in range(4)]
        self.rk = w

    @staticmethod
    def _xt(a): return ((a << 1) ^ (0x11B if a & 0x80 else 0)) & 0xFF

    def _block(self, s):
        s = [s[i] ^ self.rk[i] for i in range(16)]
        for r in range(1, self.rounds + 1):
            s = [self.SBOX[b] for b in s]
            s = [s[(i + 4 * (i % 4)) % 16] for i in range(16)]               # ShiftRows
            if r != self.rounds:
                o = []
                for c in range(4):
                    a, b, cc, d = s[4 * c:4 * c + 4]
                    x = a ^ b ^ cc ^ d
                    o += [a ^ x ^ self._xt(a ^ b), b ^ x ^ self._xt(b ^ cc), cc ^ x ^ self._xt(cc ^ d), d ^ x ^ self._xt(d ^ a)]
                s = o
            s = [s[i] ^ self.rk[16 * r + i] for i in range(16)]
        return s

    def encrypt(self, plain: str) -> str:
        if plain not in self.cache:
            b = list(plain.encode("utf-8"))
            b += [16 - len(b) % 16] * (16 - len(b) % 16)
            out = []
            for i in range(0, len(b), 16):
                out += self._block(b[i:i + 16])
            self.cache[plain] = base64.b64encode(bytes(out)).decode()
        return self.cache[plain]


def script_text(v) -> str:
    """cellToText() of the Office Script: whole numbers without decimals, NBSP -> space, trim."""
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        v = serial(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace(NBSP, " ").strip()


# ============================================================================ input reading
def hnorm(h) -> str:
    s = str(h or "").split("\n")[0]
    s = re.sub(r"\(\s*if\b.*", "", s, flags=re.I)
    s = s.replace("*", "").replace(".", " ").replace(NBSP, " ")
    return re.sub(r"\s+", " ", s).strip().lower()


def snorm(s) -> str:
    return re.sub(r"[^a-z]", "", str(s).lower())


SHEETS = {   # key: (sheet name aliases (letters only), required)
    "GD": (["generaldetails", "genraldetails", "generaldetail"], True),
    "CD": (["customerdetails", "customerdetail"], True),
    "CL": (["customerlimit", "customerlimits"], True),
    "PL": (["parentlimit", "parentlimits"], False),
    "TL": (["txnlimit", "txnlimits", "transactionlimit", "transactionlimits", "trasnactionlimit",
            "txndetails", "transactiondetails", "trasnactiondetails"], True),
    "RM": (["rmdetails", "rmdtails", "rmdetail"], False),
    "FE": (["feedetails", "feedetail"], False),
    "GU": (["guarantordetails", "guarantordetail", "gurantordetails"], False),
}
REF = ["appl ref no", "appln ref no", "application ref no"]
FIELDS = {
    "GD": dict(ref=REF, new_to_bank=["new to bank"], proposal_type=["proposal type"],
               date_of_application=["date of application"], cur_sanction_no=["current sanction no"],
               cur_sanction_date=["current sanction date"], banking_arrangement=["banking arrangement"],
               lead_bank_name=["lead bank name"], psl=["psl classification"], msme=["msme classification"],
               industry=["industry"], udyam=["udyam regn no", "udyam registration no"],
               landholding=["landholding desc", "land holding desc", "landholding description"],
               nic_code=["nic code"], nic_desc=["nic desc", "nic description"], weaker_section=["weaker section"],
               group_name=["group name"], int_done=["internal rating done"], int_rating=["internal rating"],
               int_date=["internal rating date"], int_exp=["internal rating expiry date"],
               ext_done=["external rating done"], ext_agency=["external rating agency"],
               ext_type=["external rating type"], ext_rating=["external rating"],
               ext_date=["external rating date"], ext_exp=["external rating expiry date"],
               requested=["requested amount"], remarks=["remarks"]),
    "CD": dict(ref=REF, cust_id=["cust id"], borrower_type=["applicant/borrower type", "borrower type"],
               catg=["applicant catg", "applicant category"], cif=["cif"], ucic=["ucic"], sr=["cust sr no"],
               name=["applicant name"], constitution=["constitution"], email=["email id"], contact=["contact no"],
               address=["address"], location=["location"], pin=["pin code"], pan=["pan number", "pan"],
               gstn=["gstn"], aadhaar=["aadhaar number", "aadhar number"], lei=["lei number"],
               lei_exp=["lei expiry date"], remarks=["remarks"],
               pan_enc=["pan number (encrypted)"], gstn_enc=["gstn (encrypted)"],
               aadhaar_enc=["aadhaar number (encrypted)"]),
    "CL": dict(ref=REF, requested=["requested amount"], sanctioned_date=["sanctioned date"],
               sanction_avail_last=["sanction available last date", "sanction avail last date"],
               gross=["gross sanct amt"], fung=["fung sanct amt"], nonfung=["non fung sanct amt"],
               avail_fung=["fung_avail_amt"], avail_nonfung=["nonfung_avail_amt"],
               eff_avail_fung=["fung_effective_avail_amt"], eff_avail_nonfung=["non_fung_effective_avail_amt"],
               eff_rel_fung=["effective_fung_release"], eff_rel_nonfung=["effective_non_fung_release"],
               remarks=["remarks"]),
    "PL": dict(ref=REF, sr=["limit sr no"], name=["limit name", "product"], parent=["parent limit", "parent name"],
               ref_bank=["limit ref no - bank", "limit ref no"], is_rev=["is revolving"], is_fung=["is fungible"],
               sanctioned_date=["sanctioned date"], gross=["gross sanct amt"], fung=["fung sanct amt"],
               nonfung=["non fung sanct amt"],
               eff_rel_fung=["effective_fung_release"], eff_rel_nonfung=["effective_non_fung_release"],
               eff_avail_fung=["effective_fungible_available_amt"], eff_avail_nonfung=["effective_non_fungible_avl_amt"]),
    "TL": dict(ref=REF, is_rev=["is revolving"], is_fung=["is fungible"], sanctioned_date=["sanctioned date"],
               gross=["gross sanct amt"], fung=["fung sanct amt"], nonfung=["non fung sanct amt"],
               source_system=["source system"], branch_code=["branch code"], cif=["cif"],
               facility_purpose=["facility purpose", "limit purpose"], scheme_code=["scheme code"],
               limit_type=["limit type"], limit_desc=["limit description"], product_code=["product code"],
               dp_backed=["dp backed limit"], dp_type=["dp template type"], dp_link=["dp template linking"],
               dp_freq=["dp statement freq"], dp_grace=["dp statement grace days"], drawing_power=["drawing power"],
               dp_initial=["initial dp statement date"], dp_last=["last dp statement date"],
               dp_last_recv=["last dp statement received date"], dp_last_due=["last dp statement due date"],
               dp_next_due=["next dp statement due date"], dsra=["dsra"], dsra_amount=["dsra amount"],
               margin=["customer margin %"], first_disb=["first disbursement date"], secured=["secured"],
               interest_type=["interest type"], bank_rate_type=["bank rate type"],
               applicable_rate=["applicable int rate"], spread=["spread"], ltv=["ltv"],
               pdc_nach=["pdc / nach collected"], pdc_cheques=["pdc : no of cheque"], udc=["udc collected"],
               udc_cheques=["udc : no of cheque"], repayment_mode=["repayment mode"],
               installments=["no of instalments", "no of installments"], cancellable=["cancellable"],
               project_loan=["project loan"], sco_date=["sco date"], comm_date=["actual comm opr date"],
               restructured=["restructured"], restruct_type=["restructuring type"],
               restruct_date=["restructuring date"], restruct_amount=["restructured amount"],
               sanction_last=["sanction avail last date"], limit_start=["limit start date"],
               tenor_unit=["tenor unit"], tenor=["limit tenor"], renewal=["limit renewal date"],
               expiry=["limit expiry date"], ext_expiry=["extended limit expiry date"],
               inst_guar=["institutional guaranty", "institutional guarantee"],
               inst_guar_type=["inst guarantee type"], takeover=["takeover"], takeover_bank=["takeover bank"],
               takeover_date=["takeover date"], takeover_amount=["takeover amount"],
               cap_mkt=["capital mkt exposure"], real_estate=["real estate exposure"], cre=["cre"],
               eff_rel_fung=["effective_fung_release"], eff_rel_nonfung=["effective_non_fung_release"],
               eff_avail_fung=["effective_fungible_available_amt"], eff_avail_nonfung=["effective_non_fungible_avl_amt"],
               util_fung=["fung utilised amt", "fung utilized amt"],
               util_nonfung=["non-fung utilised amt", "non fung utilised amt", "non-fung utilized amt", "non fung utilized amt"],
               remarks=["remarks"], name=["limit name", "product"], parent=["parent name", "parent limit"],
               ref_bank=["limit ref no - bank", "limit ref no"], sr=["limit sr no"]),
    "RM": dict(ref=REF, emp=["rm emp no"], name=["rm name"], contact=["rm contact no"], email=["rm email id"],
               branch=["rm b/o address", "rm branch address"], remarks=["remarks"]),
    "FE": dict(ref=REF, fee_type=["fee type"], fee_unit=["fee unit"], unit_value=["unit value (%)", "unit value"],
               pct=["% of amt"], amount=["fee amt"], gst=["gst amt (18%)", "gst amt"], total=["total fee amt"],
               remarks=["remarks"]),
    "GU": dict(ref=REF, guar_type=["guarantor type"], nature=["guaranty nature", "guarantee nature"],
               name=["guarantor name"], contact=["guarantor contact no"], email=["guarantor email"],
               address=["guarantor address"], amount=["guaranty amt", "guarantee amt"],
               expiry=["guaranty expiry date", "guarantee expiry date"],
               relation=["relation with primary borrower"], corp=["corp guarantee"], remarks=["remarks"],
               contact_enc=["guarantor contact no (encrypted)"]),
}


def _nf(*names):
    """Header spellings: 'non-fung ...' and 'non fung ...' (hnorm keeps the hyphen)."""
    out = []
    for n in names:
        for v in (n, n.replace("non-fung", "non fung")):
            if v not in out:
                out.append(v)
    return out


# Amount columns that carry the same header on the Customer Limit, Parent Limit and Txn Limit sheets.
SHEET_AMOUNTS = dict(
    rel_fung=["fung released amt"], rel_nonfung=_nf("non-fung released amt"),
    util_fung=["fung utilised amt", "fung utilized amt"], util_nonfung=_nf("non-fung utilised amt", "non-fung utilized amt"),
    gavail_fung=["gross fung avail amt"], gavail_nonfung=_nf("gross non-fung avail amt"),
    gavail_total=["total gross avail amt"],
    blk_fung=["fung blocked amt"], blk_nonfung=_nf("non-fung blocked amt"),
    frz_fung=["fung frozen amt"], frz_nonfung=_nf("non-fung frozen amt"),
    net_fung=["net fung avail amt"], net_nonfung=_nf("net non-fung avail amt"),
)
for _k in ("CL", "PL", "TL"):
    FIELDS[_k].update(SHEET_AMOUNTS)
FIELDS["CL"]["net_total"] = ["total net avail amt"]                 # entity: totalNetAvailableAmt
FIELDS["CL"]["exposure"] = ["cust exposure"]                        # entity: custExposureOutstanding (EXP_OUTSTANDING)
FIELDS["PL"]["net_total"] = FIELDS["TL"]["net_total"] = ["net avail amt", "total net avail amt"]

OPTIONAL_SILENT = {"pan_enc", "gstn_enc", "aadhaar_enc", "contact_enc", "util_fung", "util_nonfung",
                   "avail_fung", "avail_nonfung", "eff_avail_fung", "eff_avail_nonfung", "eff_rel_fung", "eff_rel_nonfung"}
OPTIONAL_SILENT |= set(SHEET_AMOUNTS) | {"net_total", "exposure"}


class Row(dict):
    """Logical field -> raw cell value (missing column -> None)."""
    def __missing__(self, k):
        return None

    def c(self, field):
        return Cell(self, field)


def read_workbook(path: str, notes: list[str]) -> dict[str, list[Row]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    by_norm = {snorm(n): n for n in wb.sheetnames}
    data: dict[str, list[Row]] = {}
    for key, (aliases, required) in SHEETS.items():
        name = next((by_norm[a] for a in aliases if a in by_norm), None)
        if name is None:
            if required:
                sys.exit(f"{path}: sheet for {key} not found (looked for {aliases}); sheets: {wb.sheetnames}")
            notes.append(f"sheet {key} not found - treated as empty")
            SHEET_META[key] = (key, {})
            data[key] = []
            continue
        it = wb[name].iter_rows(values_only=True)
        header = next(it, ())
        cols = {}
        for i, h in enumerate(header):
            cols.setdefault(hnorm(h), i)
        fmap = {}
        raw_hdr = {hnorm(h): re.sub(r"\s+", " ", str(h).split("\n")[0]).strip() for h in header if h is not None}
        for f, al in FIELDS[key].items():
            idx = next((cols[a] for a in al if a in cols), None)
            if idx is None:
                if f == "ref":
                    sys.exit(f"{path} / {name}: no 'Appl Ref No' column")
                if f not in OPTIONAL_SILENT:
                    MISSING_COLUMNS.append((name.strip(), al[0]))
            else:
                fmap[f] = idx
        SHEET_META[key] = (name.strip(), {f: raw_hdr.get(hnorm(header[i]), f) for f, i in fmap.items()})
        COL_INDEX[key] = dict(fmap)
        rows = []
        for rn, vals in enumerate(it, start=2):
            if vals is None:
                continue
            r = Row({f: (vals[i] if i < len(vals) else None) for f, i in fmap.items()})
            r = Row({f: (None if (isinstance(v, str) and (v == "" or T(v).upper() in ("NULL", "#N/A"))) else v)   # text NULL / #N/A = empty cell
                     for f, v in r.items()})
            if T(r["ref"]) == "":
                continue
            r["_row"] = rn
            r["_s"] = key
            rows.append(r)
        data[key] = rows
    wb.close()
    return data


# release JSON, keyed by lim_sub_proposal_details.appln_ref_no; per facility:
#   ucic = lim_application_details.appln_ucic, limit_sr_no_id = lim_sub_txn_facility_details.limit_sr_no_id,
#   customer_id = lim_sub_transaction_details.customer_id,
#   current_release_amt = lim_release_scc_facility_details.current_release_amt (sanctioned amount by is_fungible, as given; null if empty)


def release_entry(ucic: str, sr_id: str, cust: str, amt: str) -> str:
    js = lambda v: "null" if v == "" else json.dumps(v, ensure_ascii=False)
    return (f'    {{"ucic": {js(ucic)}, "limit_sr_no_id": {js(sr_id)}, '
            f'"customer_id": {js(cust)}, "current_release_amt": {amt}}}')

# ============================================================================ Control status texts (Control!J)
ST_COLUMNS = "Data sheet columns were inserted or deleted - see the error rows with Appl Ref No = ALL"
ST_HELD = "Held back manually"
ST_DUP = "Duplicate Appl Ref No in General Details"
ST_PTYPE = "Proposal Type missing or not in Master Keys"
ST_NO_CUST = "No Customer Details row"
ST_CL = "Needs exactly 1 Customer Limit row"
ST_NO_PARENT = "No Parent Limit row"
ST_NO_TXN = "No Txn Limit row"
ST_PARENT = ("A Parent Name (Txn Limit) or Parent Limit value matches no parent limit of this proposal - "
             "use e.g. PARENT LINE 1, PAR01, the Limit Sr No, or Customer")
ST_DUP_SR = "Two parent/txn limits of this proposal have the same Limit Sr No"
ST_FUNG = "Is Fungible must map to 1 (Yes) or 2 (No) on every Txn Limit row - the release amount depends on it"


# ============================================================================ generator
COLS = {
    'lim_application_details': 'appln_id, appln_ucic, appln_cif, appln_name, appln_ref_no, appln_ref_type, appln_wf_status, appln_wf_module, appln_status, assigned_user_id, remarks, live_from_date, live_to_date, awf_lim_appln_id, awf_records, is_deleted, is_active, is_current, create_date, update_date, system_flag, requested_amount, current_stage, current_status_code, sanction_letter_uploaded, facility_agreement_uploaded, limit_status, pan, aadhaar, customer_type, customer_category, appln_date, rm_emp_no, rm_email, rm_name, proposal_type, appln_stage, old_appln_id',
    'lim_sub_proposal_details': 'proposal_details_id, client_id, appln_ref_no, new_to_bank, proposal_type, date_of_application, original_sanction_no, original_date_of_sanction, current_sanction_no, current_date_of_sanction, banking_arrangement, lead_bank_name, business_sector, business_sub_sector, industry, udyam_registration_no, landholding_description, nic_code, weaker_section, group_name, internal_rating_done, internal_rating, internal_rating_date, internal_rating_exp_date, external_rating_done, external_rating_agency, external_rating, external_rating_date, external_rating_expiry_date, branch_name, branch_code, source_system, takeover, takeover_bank, takeover_date, takeover_amount, proposed_amount, entity_freezed, entity_color_code, remarks, live_from_date, live_to_date, awf_proposal_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, proposal_id, nic_desc, external_rating_type, old_proposal_details_id, old_proposal_id, psl_classification, msme_classification',
    'lim_awf_forms_map': 'proposal_id, form_code, awf_id, module_code, is_active, created_by, created_date, updated_by, updated_date, form_status, user_id, master_id, wf_in_progress',
    'lim_sub_customer_details': 'customer_details_id, client_id, proposal_id, customer_type, customer_category, cust_id, ucic_no, cust_serial_no, borrower_name, constitution, borrower_email_id, borrower_contact_no, borrower_address, borrower_location, pin_code, pan_no, gstn, lei_no, lei_expiry_date, entity_color_code, remarks, live_from_date, live_to_date, awf_customer_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, new_to_bank, nbfc, appln_ref_no, aadhaar, old_customer_details_id, old_proposal_id',
    'lim_sub_cust_facility_details': 'cust_facility_details_id, proposal_id, prim_cust_name, cust_id, app_ref_no, ref_date_time, exp_outstanding, cust_bal_outstanding, total_net_available_amt, net_non_fungible_avl_amt, net_fungible_available_amt, non_fungible_frozen_amt, non_fungible_blocked_amt, total_available, sanc_avail_last_dt, nonfung_avail_amt, fung_avail_amt, fungible_frozen_amt, fungible_blocked_amt, non_fungible_utilised_amt, fungible_utilised_amt, non_fungible_released_amt, fungible_released_amt, non_fungible_sanc_amt, fungible_sanctioned_amt, gross_sanctioned_amount, req_amt, remarks, live_from_date, live_to_date, awf_cust_facility_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, sanctioned_date, old_cust_facility_details_id, old_proposal_id, effective_fung_release, effective_non_fung_release, gross_fungible_available_amt, gross_non_fungible_avl_amt, total_gross_available_amt, dp_fung_amt, dp_non_fung_amt, effective_fungible_available_amt, effective_non_fungible_avl_amt',
    'lim_sub_txn_facility_details': 'facility_details_id, proposal_id, app_ref_no, cust_id, prim_cust_name, parent_limit_type, parent_limit, limit_sr_no_id, parent_name, limit_name, limit_id, limit_sr_no, limit_ref_no_bank, is_revolving, is_transactional, is_fungible, gross_sanctioned_amount, sanctioned_date, fungible_sanctioned_amt, non_fungible_sanc_amt, fungible_released_amt, non_fungible_released_amt, fungible_utilised_amt, non_fungible_utilised_amt, gross_fungible_available_amt, gross_non_fungible_avl_amt, total_gross_available_amt, fungible_blocked_amt, non_fungible_blocked_amt, fungible_frozen_amt, non_fungible_frozen_amt, net_fungible_available_amt, net_non_fungible_avl_amt, total_net_available_amt, old_facility_details_id, old_proposal_id, effective_fung_release, effective_non_fung_release, outstanding_fung, outstanding_non_fung, dp_backed_amt, remarks, live_from_date, live_to_date, awf_facility_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, dp_backed_limit, dp_templ_type, dp_templ_linking, drawing_power, effective_fungible_available_amt, effective_non_fungible_avl_amt, dp_fung_amt, dp_non_fung_amt, expiry_status, is_closed',
    'lim_sub_transaction_details': 'facility_details_id, proposal_id, app_ref_no, cust_id, prim_cust_name, source_system, branch_code, branch_name, customer_id, facility_purpose, scheme_code, facility_type, facility_desc, product_code, drawing_power, stmt_freq, stmt_grace_days, dsra, dsra_amount, cust_margin_pct, first_disb_date, interest_type, bank_rate_type, spread, applicable_rate, secured, ltv, pdc_nach, no_of_cheques, udc_collected, no_of_installments, repayment_mode, sco_date, project_loan, cancellable, actual_comm_date, restruct_type, restructured, restruct_amount, restruct_date, limit_start_date, sanction_last_date, facility_tenor, tenor_unit, limit_expiry_date, limit_renewal_date, inst_guar_type, inst_guarantee, takeover_bank, takeover, takeover_amount, takeover_date, capital_mkt_exp, cre, real_estate_exp, remarks, live_from_date, live_to_date, awf_facility_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, dp_backed_limit, dp_templ_type, dp_templ_linking, no_of_cheques_udc, old_facility_details_id, old_proposal_id, extended_limit_expiry_date, last_dp_statement_due_date, next_dp_statement_due_date, initial_dp_statement_date, last_dp_statement_received_date, last_dp_statement_date',
    'lim_sub_guarantor_details': 'guarantor_details_id, proposal_id, client_id, facility_id, facility_sr_no, guarantor_type, guarantee_nature, guarantor_name, guarantor_contact_no, guarantor_email, guarantor_address, guarantee_amount, guarantee_expiry_date, entity_color_code, remarks, live_from_date, live_to_date, awf_guarantor_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, reln_pri_borrower, personal_corp_guarantee, old_guarantor_details_id, old_proposal_id',
    'lim_sub_rm_details': 'rm_details_id, proposal_id, cust_serial_no, rm_emp_no, rm_name, rm_contact_no, rm_email_id, entity_color_code, remarks, live_from_date, live_to_date, awf_rm_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, rm_branch_address, old_rm_details_id, old_proposal_id',
    'lim_sub_fee_details': 'fee_details_id, client_id, proposal_id, fee_type, fee_unit, unit_value, percent_of_amount, amount, gst_amount, total_amount, remarks, live_from_date, live_to_date, awf_fee_details_id, awf_records, is_deleted, is_active, is_current, created_date, updated_date, old_fee_details_id, old_proposal_id',
    'lim_scc_details': 'lim_scc_id, proposal_id, lim_scc_facility_details_ids, remarks, live_from_date, live_to_date, auth_status, lim_awf_scc_id, is_current, is_deleted, is_active, is_latest, awf_records, create_date, update_date',
    'lim_release_details': 'lim_release_id, proposal_id, lim_release_scc_facility_details_ids, remarks, live_from_date, live_to_date, auth_status, lim_awf_release_id, is_current, is_deleted, is_active, is_latest, awf_records, create_date, update_date',
    'lim_scc_facility_details': 'lim_scc_facility_details_id, lim_scc_id, proposal_id, facility_details_id, limit_approved_amt, approved_date, total_limit_released_till_date, limit_available_for_release, last_released_amount, last_released_date, limit_amt_to_be_released, limit_amt_to_be_released_date, is_initial, final_flag, scc_version, is_facility_blocked_or_frozen, remarks, live_from_date, live_to_date, auth_status, awf_lim_scc_facility_details_id, is_deleted, is_active, is_current, is_latest, awf_records, create_date, update_date, facility_documents, deferral_doc_ids',
    'lim_release_scc_facility_details': 'lim_release_scc_facility_details_id, lim_scc_facility_details_id, lim_scc_id, proposal_id, limit_approved_amt, approved_date, cad_released_till_date, current_release_amt, current_release_amt_date, limit_available_for_release, balance, last_released_amount, last_released_date, final_flag, onhold, remarks, live_from_date, live_to_date, auth_status, awf_lim_release_scc_facility_details_id, is_deleted, is_active, is_current, is_latest, awf_records, create_date, update_date, scc_released_till_date, lim_release_id',
}
NCOLS = {t: c.count(",") + 1 for t, c in COLS.items()}

HEADER = ("-- Limit setup load (PostgreSQL). One DO block = one proposal = one transaction. "
          "Safe to re-run: existing proposals are skipped.")


def ins(table: str, vals: list) -> str:
    assert len(vals) == NCOLS[table], (table, len(vals), NCOLS[table])
    return f"    INSERT INTO {table} ({COLS[table]}) VALUES ({', '.join(map(str, vals))});"


def K(ref) -> str:
    """Excel matching key for an Appl Ref No (case-insensitive)."""
    return T(ref).upper()


def parent_text(v) -> str:
    """Parent Name / Parent Limit cell; 'Customer Limit' counts as 'Customer'."""
    s = T(v)
    return "Customer" if s.upper() == "CUSTOMER LIMIT" else s


def first_int_sr(v):
    """IF(AND(VALUE(x)>0, VALUE(x)=INT(VALUE(x))), VALUE(x), <fallback>)."""
    x = value(v)
    if x is None or x <= 0 or x != int(x):
        return None
    return int(x)


class Generator:
    def __init__(self, data, mk: MasterKeys, cfg: Config, aes: Aes | None, hold: set[str]):
        self.d, self.mk, self.cfg, self.aes, self.hold = data, mk, cfg, aes, {h.upper() for h in hold}
        self.not_encrypted = Counter()
        self.release_rows: list[str] = []            # release JSON entries of the block being built
        self.prepare()

    # ------------------------------------------------------------ per-sheet helper columns
    def prepare(self):
        d, mk, rel = self.d, self.mk, self.cfg.rel()
        self.by = {}
        for s, rows in d.items():
            g = defaultdict(list)
            seen = Counter()
            for r in rows:
                r["A"] = T(r["ref"])
                r["key"] = K(r["ref"])
                seen[r["key"]] += 1
                r["k"] = seen[r["key"]]                 # h_k: running count of this ref in the sheet
                g[r["key"]].append(r)
            self.by[s] = g

        # primary customer of a ref: first "Primary" row, else first row
        self.prim = {}
        for key, rows in self.by["CD"].items():
            self.prim[key] = next((r for r in rows if T(r["catg"]).lower() == "primary"), rows[0])
        self.first_cl = {key: rows[0] for key, rows in self.by["CL"].items()}
        for r in d["RM"]:                                       # RM Emp No typed as text with a leading ': '000230 -> 000230
            e = T(r["emp"]) if isinstance(r["emp"], str) else ""
            if e.startswith("'"):
                r["emp"] = e[1:]
        self.first_rm = {key: rows[0] for key, rows in self.by["RM"].items()}

        # Parent Limit: h_name, h_code, h_lid, h_sr
        for key, rows in self.by["PL"].items():
            name_seen = Counter()
            for r in rows:
                r["H"] = T(r["name"])
                r["I"] = (mk.raw("limitName", r["H"]) or "") if r["H"] else ""
                name_seen[r["H"].upper()] += 1
                r["J"] = f"{name_seen[r['H'].upper()]:02d}"
                r["Ksr"] = first_int_sr(r["sr"]) or r["k"]
                r["L"] = value(r["fung"]) or 0
                r["M"] = value(r["nonfung"]) or 0
                r["DA"] = parent_text(r["parent"])
        self.pl_keys = {}
        for key, rows in self.by["PL"].items():
            cz, cw, cx = {}, {}, Counter()
            for r in rows:
                cz.setdefault((r["H"] + " " + str(r["Ksr"])).upper(), r["Ksr"])
                cw.setdefault((r["I"] + r["J"]).upper(), r["Ksr"])
                cx[r["H"].upper()] += 1
            self.pl_keys[key] = (cz, cw, cx, {r["H"].upper(): r["Ksr"] for r in reversed(rows)},
                                 {r["Ksr"] for r in rows})

        # Txn Limit
        for key, rows in self.by["TL"].items():
            pls = self.by["PL"].get(key, [])
            pl_name_count = Counter(p["H"].upper() for p in pls)
            max_psr = max((p["Ksr"] for p in pls), default=0)
            name_seen = Counter()
            cl = self.first_cl.get(key)
            for r in rows:
                r["J"] = T(r["name"])
                r["Kc"] = (mk.raw("limitName", r["J"]) or "") if r["J"] else ""
                name_seen[r["J"].upper()] += 1
                r["L"] = f"{pl_name_count[r['J'].upper()] + name_seen[r['J'].upper()]:02d}"
                r["GC"] = parent_text(r["parent"])
                r["M"] = self.resolve_parent(key, r["GC"])
                r["N"] = first_int_sr(T(r["sr"])) or (max_psr + r["k"])
                r["O"] = value(r["fung"]) or 0
                r["P"] = value(r["nonfung"]) or 0
                r["Q"] = r["O"] * rel
                r["R"] = r["P"] * rel
                r["S"] = cl["sanctioned_date"] if cl else None
                r["Tcl"] = cl["sanction_avail_last"] if cl else None
                r["V"] = 1 if T(r["dp_backed"]).lower() == "yes" else 0
                fs = T(r["is_fung"])                                   # is_fungible id: 1 = Yes, 2 = No
                r["FU"] = (mk.raw("isFungible", fs) or "") if fs else ""
                r["GF"] = 1 if r["GC"] != "" and r["GC"].upper() != "CUSTOMER" and r["M"] == 0 else 0

        # Parent Limit: parent resolution + released amounts (SUMIFS over Txn rows)
        for key, rows in self.by["PL"].items():
            txns = self.by["TL"].get(key, [])
            for r in rows:
                r["DB"] = self.resolve_parent(key, r["DA"])
                r["DC"] = 1 if r["DA"] != "" and r["DA"].upper() != "CUSTOMER" and r["DB"] in (0, r["Ksr"]) else 0
                r["N"] = min(sum(t["Q"] for t in txns if t["M"] == r["Ksr"]), r["L"])
                r["O"] = min(sum(t["R"] for t in txns if t["M"] == r["Ksr"]), r["M"])

        # duplicate Limit Sr No inside a proposal (parents + txns share one number space)
        for key in set(self.by["PL"]) | set(self.by["TL"]):
            nums = Counter([p["Ksr"] for p in self.by["PL"].get(key, [])] +
                           [t["N"] for t in self.by["TL"].get(key, [])])
            for p in self.by["PL"].get(key, []):
                p["CY"] = 1 if nums[p["Ksr"]] > 1 else 0
            for t in self.by["TL"].get(key, []):
                t["GE"] = 1 if nums[t["N"]] > 1 else 0

    def resolve_parent(self, key, s):
        """h_psr / h_parent_ref: Customer -> 0; NAME n; CODEnn (PAR01); unique NAME; Sr No; else 0."""
        if s == "" or s.upper() == "CUSTOMER" or key not in self.pl_keys:
            return 0
        cz, cw, cx, first_by_name, srs = self.pl_keys[key]
        u = s.upper()
        if u in cz:
            return cz[u]
        if u in cw:
            return cw[u]
        if cx[u] == 1:
            return first_by_name[u]
        x = value(s)
        return x if x is not None and x in srs else 0

    # ------------------------------------------------------------ Control
    def control(self):
        for sheet, col in MISSING_COLUMNS:
            ERRORS.add_sheet(sheet, col, f"Data sheet columns were inserted or deleted (column '{col}' not found in the header row)")
        """Control sheet: status per General Details row (first failing check, as in the workbook) plus
        one error-report row per offending cell, so the user sees every problem at once."""
        gd_rows = defaultdict(list)
        for g in self.d["GD"]:
            gd_rows[g["key"]].append(g)
        require_parent = self.cfg.require_parent_limit.strip().upper() == "Y"
        out = []
        for g in self.d["GD"]:
            key = g["key"]
            by = {s: self.by[s].get(key, []) for s in ("CD", "CL", "PL", "TL", "RM", "FE", "GU")}
            n = {s: len(v) for s, v in by.items()}
            pt = T(g["proposal_type"])
            ptype = self.mk.raw("proposalType", pt) if pt else None
            checks = []                                   # (Control status text, [(row, field, detail), ...])
            if ERRORS.block_all or MISSING_COLUMNS:
                checks.append((ST_COLUMNS, [(g, "ref", ", ".join(f"{sh}: '{c}'" for sh, c in MISSING_COLUMNS))]))
            if key in self.hold:
                checks.append((ST_HELD, [(g, "ref", "--hold on the command line")]))
            if len(gd_rows[key]) > 1:
                checks.append((ST_DUP, [(g, "ref", "rows " + ", ".join(str(x["_row"]) for x in gd_rows[key]))]))
            if ptype in (None, ""):
                checks.append((ST_PTYPE, [(g, "proposal_type", "blank" if pt == "" else f"'{pt}' not in master key file")]))
            if n["CD"] == 0:
                checks.append((ST_NO_CUST, [(g, "ref", "no Customer Details row with this Appl Ref No")]))
            if n["CL"] == 0:
                checks.append((ST_CL, [(g, "ref", "0 Customer Limit rows found")]))
            elif n["CL"] > 1:
                checks.append((ST_CL, [(r, "ref", f"{n['CL']} Customer Limit rows found") for r in by["CL"]]))
            if require_parent and n["PL"] == 0:
                checks.append((ST_NO_PARENT, [(g, "ref", "REQUIRE_PARENT_LIMIT = Y")]))
            if n["TL"] == 0:
                checks.append((ST_NO_TXN, [(g, "ref", "no Txn Limit row with this Appl Ref No")]))
            bad_parent = [(t, "parent", f"Parent Name '{t['GC']}' not found") for t in by["TL"] if t["GF"]]
            bad_parent += [(p, "parent", f"Parent Limit '{p['DA']}' " + ("points to itself" if p["DB"] == p["Ksr"]
                            else "not found")) for p in by["PL"] if p["DC"]]
            if bad_parent:
                checks.append((ST_PARENT, bad_parent))
            dup_sr = [(p, "sr", f"Limit Sr No {p['Ksr']}") for p in by["PL"] if p["CY"]]
            dup_sr += [(t, "sr", f"Limit Sr No {t['N']}") for t in by["TL"] if t["GE"]]
            if dup_sr:
                checks.append((ST_DUP_SR, dup_sr))
            if self.cfg.rel() == 1:
                bad_fung = [(t, "is_fung", f"Is Fungible '{T(t['is_fung'])}' maps to '{t['FU']}', expected 1 or 2")
                            for t in by["TL"] if t["FU"] not in ("1", "2")]
                if bad_fung:
                    checks.append((ST_FUNG, bad_fung))
            for status, cells in checks:
                for row, field, detail in cells:
                    ERRORS.add(row, field, f"{status} ({detail})", "CONTROL")
            out.append((g, n, checks[0][0] if checks else "OK"))
        # child rows whose Appl Ref No is not in General Details are skipped by the workbook as well
        for s in ("CD", "CL", "PL", "TL", "RM", "FE", "GU"):
            for r in self.d[s]:
                if r["key"] not in gd_rows:
                    ERRORS.add(r, "ref", "Appl Ref No not found in General Details - row ignored", "ROW IGNORED")
        return out

    # ------------------------------------------------------------ encrypted helpers
    def enc(self, row, plain_field, enc_field, label):
        """Returns (text_for_sql or '', was_missing_key)."""
        pre = T(row[enc_field])
        if pre:
            return pre
        plain = script_text(row[plain_field])
        if plain == "":
            return ""
        if self.aes is None:
            self.not_encrypted[label] += 1
            return ""
        return self.aes.encrypt(plain)

    @staticmethod
    def encd(x, plain, label):
        """Encrypted value quoted; NULL when blank; NULL /* NOT ENCRYPTED */ when no key / helper value."""
        if x:
            return f"'{x}'"
        return "NULL" if T(plain) == "" else f"NULL /* NOT ENCRYPTED: run Office Script for {label} */"

    # ------------------------------------------------------------ one DO block
    def block(self, g, n) -> list[str]:
        c, mk = self.cfg, self.mk
        FROM, TO, AWF, NOW = c.frm(), c.to(), c.awf(), c.ts()
        key, A = g["key"], g["A"]
        Aq = esc(A)
        custs, cls_, pls, txns = (self.by[s].get(key, []) for s in ("CD", "CL", "PL", "TL"))
        guars, rms, fees = (self.by[s].get(key, []) for s in ("GU", "RM", "FE"))
        prim, rm1 = self.prim.get(key), self.first_rm.get(key)
        self.release_rows = []
        prim_name = Q(prim["name"]) if prim else "NULL"
        nfac = len(pls) + len(txns)
        scc_on = c.rel() == 1 and len(txns) > 0
        ptype_raw = mk.raw("proposalType", T(g["proposal_type"])) or ""

        def fmap(form, awf_id, master):
            return ins("lim_awf_forms_map", ["v_proposal_id", f"'{form}'", awf_id, f"'{form}'", "1", c.maker_id,
                                             NOW, c.checker_id, NOW, "99", c.maker_id, master, "0"])

        L = [f"-- ===== {A} =====", "DO $load$", "BEGIN",
             f"    IF EXISTS (SELECT 1 FROM lim_application_details WHERE appln_ref_no = '{Aq}' AND is_current = 1 "
             f"AND proposal_type = '{ptype_raw}') THEN RAISE NOTICE '{Aq}: SKIPPED - already loaded with the same "
             f"proposal type'; RETURN; END IF;"]
        if T(g["proposal_type"]).lower() == "renewal":
            if c.renewal_needs_stage4.strip().upper() == "Y":
                u = esc(T(prim["ucic"]) if prim else "")
                L.append(f"    IF NOT EXISTS (SELECT 1 FROM lim_application_details WHERE appln_ucic = '{u}' AND "
                         f"is_current = 1 AND appln_stage = 4) THEN RAISE NOTICE '{Aq}: SKIPPED - renewal needs a "
                         f"current application for UCIC {u} with appln_stage = 4'; RETURN; END IF;")
        else:
            L.append(f"    IF EXISTS (SELECT 1 FROM lim_application_details WHERE appln_ref_no = '{Aq}' AND "
                     f"is_current = 1) THEN RAISE NOTICE '{Aq}: SKIPPED - same Appl Ref No already exists with a "
                     f"different proposal type'; RETURN; END IF;")
            u = esc(T(prim["ucic"]) if prim else "")
            if u:                                           # same UCIC already has a current application -> skip
                L.append(f"    IF EXISTS (SELECT 1 FROM lim_application_details WHERE appln_ucic = '{u}' AND "
                         f"is_current = 1) THEN RAISE NOTICE '{Aq}: SKIPPED - an application with the same UCIC "
                         f"{u.replace('%', '%%')} already exists'; RETURN; END IF;")

        # ---- DECLARE
        L += ["  DECLARE",
              "    v_proposal_id bigint := nextval('limit_proposal_id_seq');",
              "    v_prop_det_id bigint := nextval('lim_proposal_details_id_seq');",
              "    v_cust_fac_id bigint := nextval('cust_facility_details_id_seq');"]
        if scc_on:
            L += ["    v_scc_id bigint := nextval('lim_scc_id_seq');",
                  "    v_rel_id bigint := nextval('lim_release_id_seq');"]
        L += [f"    v_cust_det_id_{r['k']} bigint := nextval('limit_customer_details_id_seq');" for r in custs]
        L += [f"    v_fac_id_{r['Ksr']} bigint := nextval('txn_facility_details_id_seq');" for r in pls]
        L += [f"    v_fac_id_{r['N']} bigint := nextval('txn_facility_details_id_seq');" for r in txns]
        L += [f"    v_guar_id_{r['k']} bigint := nextval('guarantor_details_id_seq');" for r in guars]
        L += [f"    v_rm_id_{r['k']} bigint := nextval('limit_rm_details_id_seq');" for r in rms]
        L += [f"    v_fee_id_{r['k']} bigint := nextval('limit_fee_details_id_seq');" for r in fees]
        if scc_on:
            L += [f"    v_scc_fac_id_{r['N']} bigint := nextval('lim_scc_facility_details_id_seq');" for r in txns]
            L += [f"    v_rel_fac_id_{r['N']} bigint := nextval('lim_release_scc_facility_details_id_seq');" for r in txns]
        L.append("  BEGIN")

        # ---- lim_application_details
        pan_a = self.enc(prim, "pan", "pan_enc", "PAN") if prim else ""
        aad_a = self.enc(prim, "aadhaar", "aadhaar_enc", "Aadhaar") if prim else ""
        L.append(ins("lim_application_details", [
            "v_proposal_id", Q(prim["ucic"]) if prim else "NULL", Q(prim["cif"]) if prim else "NULL", prim_name,
            Q(A), "NULL", "NULL", c.cfg_q(c.appln_wf_module), c.cfg_q(c.appln_status), c.checker_id, "NULL",
            FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "0", NUM(g["requested"]), c.cfg_q(c.current_stage),
            c.cfg_q(c.current_status_code), "0", "0", "'1'", Q(pan_a), Q(aad_a),
            mk.q("customerType", prim.c("borrower_type")) if prim else "NULL", "NULL", "NULL",
            Q(rm1["emp"]) if rm1 else "NULL", Q(rm1["email"]) if rm1 else "NULL", Q(rm1["name"]) if rm1 else "NULL",
            mk.q("proposalType", g.c("proposal_type")), "1", "0"]))

        # ---- lim_sub_proposal_details (+ forms map)
        ext_yes = T(g["ext_done"]).lower() == "yes"
        grp = T(g["group_name"])
        ext_type = "0"
        if ext_yes:
            ext_type = mk.n("externalRatingType", g.c("ext_type"), "0")
        L.append(ins("lim_sub_proposal_details", [
            "v_prop_det_id", "NULL", Q(A), mk.q("newToBank", g.c("new_to_bank")), mk.q("proposalType", g.c("proposal_type")),
            DT(g.c("date_of_application")), "NULL", "NULL", Q(g["cur_sanction_no"]), DT(g.c("cur_sanction_date")),
            mk.q("bankingArrangement", g.c("banking_arrangement")), mk.q("leadBankName", g.c("lead_bank_name")),
            "NULL", "NULL", Q(g["industry"]), Q(g["udyam"]), mk.q("landholdingDescription", g.c("landholding")),
            Q_na(g["nic_code"]), mk.q("weakerSection", g.c("weaker_section")),
            "NULL" if grp == "" or grp.upper() == "NA" else mk.q("groupName", g.c("group_name")),
            mk.q("internalRatingDone", g.c("int_done")),
            mk.q("internalRating", g.c("int_rating")) if T(g["int_done"]).lower() == "yes" else "NULL",
            DT(g.c("int_date")), DT(g.c("int_exp")), mk.q("externalRatingDone", g.c("ext_done")),
            mk.q("externalRatingAgency", g.c("ext_agency")) if ext_yes else "NULL",
            mk.q("externalRating", g.c("ext_rating")) if ext_yes else "NULL",
            DT(g.c("ext_date")) if ext_yes else "NULL", DT(g.c("ext_exp")) if ext_yes else "NULL",
            "NULL", "NULL", "NULL", "'0'", "NULL", "NULL", "0.00", NUM(g["requested"]), "0", "NULL", Q(g["remarks"]),
            FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "v_proposal_id", Q_na(g["nic_desc"]), ext_type, "0", "0",
            mk.q("pslClassification", g.c("psl")), mk.q("msmeClassification", g.c("msme"))]))
        L.append(fmap("lim_proposal_details", "0", "v_prop_det_id"))

        # ---- customers
        for r in custs:
            v = f"v_cust_det_id_{r['k']}"
            sr = T(r["sr"])
            pan, gst, aad = (self.enc(r, "pan", "pan_enc", "PAN"), self.enc(r, "gstn", "gstn_enc", "GSTN"),
                             self.enc(r, "aadhaar", "aadhaar_enc", "Aadhaar"))

            encd = self.encd
            L.append(ins("lim_sub_customer_details", [
                v, "NULL", "v_proposal_id", mk.q("customerType", r.c("borrower_type")), mk.q("customerCategory", r.c("catg")),
                Q(r["cust_id"]), Q(r["ucic"]), "1" if sr == "" else (text_fmt(value(sr), 0) if value(sr) is not None else "1"),
                Q(r["name"]), mk.n("constitution", r.c("constitution")), Q(r["email"]), Q(r["contact"]), Q(r["address"]),
                Q(r["location"]), Q(r["pin"]), encd(pan, r["pan"], "PAN"), encd(gst, r["gstn"], "GSTN"), Q(r["lei"]),
                DT(r.c("lei_exp")), "NULL", Q(r["remarks"]), FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "0", "NULL",
                Q(r["A"]), encd(aad, r["aadhaar"], "Aadhaar"), "0", "0"]))
            L.append(fmap("lim_customer_details", v if len(custs) > 1 else "0", v))

        # ---- customer limit (exactly one row)
        cl = cls_[0] if cls_ else Row({"A": A, "_row": 0, "_s": "CL"})   # no Customer Limit row: only in the dry run of a blocked proposal
        f2 = lambda x: text_fmt(x, 2)
        L.append(ins("lim_sub_cust_facility_details", [
            "v_cust_fac_id", "v_proposal_id", prim_name, "NULL", Q(cl["A"]), "NULL", AMT(cl.c("exposure")), "NULL",
            AMT(cl.c("net_total")), AMT(cl.c("net_nonfung")), AMT(cl.c("net_fung")),
            AMT(cl.c("frz_nonfung")), AMT(cl.c("blk_nonfung")), "NULL", DT(cl.c("sanction_avail_last")),
            AMT(cl.c("avail_nonfung")), AMT(cl.c("avail_fung")),
            AMT(cl.c("frz_fung")), AMT(cl.c("blk_fung")), AMT(cl.c("util_nonfung")), AMT(cl.c("util_fung")),
            AMT(cl.c("rel_nonfung")), AMT(cl.c("rel_fung")),
            AMT(cl.c("nonfung")), AMT(cl.c("fung")), AMT(cl.c("gross")), AMT(cl.c("requested")), Q(cl["remarks"]),
            FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, DT(cl.c("sanctioned_date")), "0", "0",
            AMT(cl.c("eff_rel_fung")), AMT(cl.c("eff_rel_nonfung")),
            AMT(cl.c("gavail_fung")), AMT(cl.c("gavail_nonfung")), AMT(cl.c("gavail_total")),
            "0.00", "0.00", AMT(cl.c("eff_avail_fung")), AMT(cl.c("eff_avail_nonfung"))]))
        L.append(fmap("lim_cust_facility_details", "v_cust_fac_id" if len(cls_) > 1 else "0", "v_cust_fac_id"))

        # ---- parent limits
        for p in pls:
            v = f"v_fac_id_{p['Ksr']}"
            L.append(ins("lim_sub_txn_facility_details", [
                v, "v_proposal_id", Q(p["A"]), "NULL", prim_name, "'TL'" if p["DB"] > 0 else "'CL'", f"'{to_text(p['DB'])}'",
                "NULL" if p["I"] == "" else f"'{p['I']}{p['J']}'", "NULL",
                f"NULL /* UNMAPPED limitName: {comment_safe(p['H'])} */" if p["I"] == "" else f"'{p['I']}'",
                f"'{p['J']}'", to_text(p["Ksr"]), Q(p["ref_bank"]), mk.n("isRevolving", p.c("is_rev")), "0",
                mk.n("isFungible", p.c("is_fung")), AMT(p.c("gross")), DT_or(p.c("sanctioned_date"), cl.c("sanctioned_date")),
                AMT(p.c("fung")), AMT(p.c("nonfung")), AMT(p.c("rel_fung")), AMT(p.c("rel_nonfung")),
                AMT(p.c("util_fung")), AMT(p.c("util_nonfung")),
                AMT(p.c("gavail_fung")), AMT(p.c("gavail_nonfung")), AMT(p.c("gavail_total")),
                AMT(p.c("blk_fung")), AMT(p.c("blk_nonfung")), AMT(p.c("frz_fung")), AMT(p.c("frz_nonfung")),
                AMT(p.c("net_fung")), AMT(p.c("net_nonfung")), AMT(p.c("net_total")), "0", "0",
                AMT(p.c("eff_rel_fung")), AMT(p.c("eff_rel_nonfung")),
                "NULL", "NULL", "NULL", "NULL", FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "0", "0", "0", "0",
                AMT(p.c("eff_avail_fung")), AMT(p.c("eff_avail_nonfung")), "0.00", "0.00", "0", "0"]))
            if p["I"] == "":
                TALLY.unmapped[("limitName", p["H"])] += 1
                ERRORS.add(p, "name", f"UNMAPPED limitName: '{p['H']}' not in master key file", "UNMAPPED")
            L.append(fmap("lim_txn_facility_details", v if nfac > 1 else "0", v))

        # ---- txn limits
        for t in txns:
            v = f"v_fac_id_{t['N']}"
            dp = t["V"] == 1
            L.append(ins("lim_sub_txn_facility_details", [
                v, "v_proposal_id", Q(t["A"]), "NULL", prim_name, "'CL'" if t["GC"].upper() == "CUSTOMER" else "'TL'",
                f"'{to_text(t['M'])}'", "NULL" if t["Kc"] == "" else f"'{t['Kc']}{t['L']}'", "NULL",
                f"NULL /* UNMAPPED limitName: {comment_safe(t['J'])} */" if t["Kc"] == "" else f"'{t['Kc']}'",
                f"'{t['L']}'", to_text(t["N"]), Q(t["ref_bank"]), mk.n("isRevolving", t.c("is_rev")), "1",
                mk.n("isFungible", t.c("is_fung")), AMT(t.c("gross")), DT_or(t.c("sanctioned_date"), cl.c("sanctioned_date")),
                AMT(t.c("fung")), AMT(t.c("nonfung")), AMT(t.c("rel_fung")), AMT(t.c("rel_nonfung")),
                AMT(t.c("util_fung")), AMT(t.c("util_nonfung")),
                AMT(t.c("gavail_fung")), AMT(t.c("gavail_nonfung")), AMT(t.c("gavail_total")),
                AMT(t.c("blk_fung")), AMT(t.c("blk_nonfung")), AMT(t.c("frz_fung")), AMT(t.c("frz_nonfung")),
                AMT(t.c("net_fung")), AMT(t.c("net_nonfung")), AMT(t.c("net_total")), "0", "0",
                AMT(t.c("eff_rel_fung")), AMT(t.c("eff_rel_nonfung")),
                "NULL", "NULL", "NULL", "NULL", FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "0", "0", "0", AMT(t.c("drawing_power")),
                AMT(t.c("eff_avail_fung")), AMT(t.c("eff_avail_nonfung")), "NULL", "NULL", "0", "0"]))
            if t["Kc"] == "":
                TALLY.unmapped[("limitName", t["J"])] += 1
                ERRORS.add(t, "name", f"UNMAPPED limitName: '{t['J']}' not in master key file", "UNMAPPED")
            L.append(fmap("lim_txn_facility_details", v if nfac > 1 else "0", v))
            fac_desc = "NULL" if T(t["limit_type"]) == "" else \
                "'" + esc(T(t["limit_desc"])).replace("\r", "").replace("\n", "' || chr(10) || '") + "'"
            L.append(ins("lim_sub_transaction_details", [
                v, "v_proposal_id", Q(t["A"]), "NULL", prim_name, mk.q("sourceSystem", t.c("source_system")),
                mk.q("branchCode", t.c("branch_code")), "NULL", Q(t["cif"]), Q(t["facility_purpose"]), Q(t["scheme_code"]),
                mk.q("facilityType", t.c("limit_type"), tags=("facilityType1", "facilityType2")), fac_desc, mk.q("productCode", t.c("product_code")),
                NUM(t["drawing_power"]) if dp else "NULL", mk.q("stmtFreq", t.c("dp_freq")) if dp else "NULL",
                NUM(t["dp_grace"], 0) if dp else "0", mk.n("dsra", t.c("dsra"), "0"), NUM(t["dsra_amount"]),
                NUM(t["margin"]), DT(t.c("first_disb")), mk.q("interestType", t.c("interest_type")),
                mk.q("bankRateType", t.c("bank_rate_type")), NUM(t["spread"]), Q(t["applicable_rate"]),
                "1" if T(t["secured"]).lower() == "yes" else "0", Q(t["ltv"]), mk.q("pdcNach", t.c("pdc_nach")),
                NUM(t["pdc_cheques"], 0), mk.n("udcCollected", t.c("udc"), "0"), NUM(t["installments"], 0),
                mk.q("repaymentMode", t.c("repayment_mode")), DT(t.c("sco_date")), mk.n("projectLoan", t.c("project_loan"), "0"),
                "1" if T(t["cancellable"]).lower() == "yes" else "0", DT(t.c("comm_date")),
                mk.q("restructType", t.c("restruct_type")), mk.n("restructured", t.c("restructured"), "0"),
                NUM(t["restruct_amount"]), DT(t.c("restruct_date")), DT(t.c("limit_start")),
                DT_or(t.c("sanction_last"), cl.c("sanction_avail_last")), NUM(t["tenor"], 0), mk.q("tenorUnit", t.c("tenor_unit")),
                DT(t.c("expiry")), DT(t.c("renewal")), mk.q("instGuarType", t.c("inst_guar_type")),
                mk.n("instGuarantee", t.c("inst_guar"), "0"), mk.q("takeoverBank", t.c("takeover_bank")),
                mk.n("takeover", t.c("takeover"), "0"), NUM(t["takeover_amount"]), DT(t.c("takeover_date")),
                "1" if T(t["cap_mkt"]).lower() == "yes" else "0", mk.n("cre", t.c("cre"), "0"),
                mk.n("realEstateExp", t.c("real_estate"), "0"), Q(t["remarks"]), FROM, TO, "0", AWF, "0", "1", "1",
                NOW, NOW, str(t["V"]), mk.n("dpTemplateType", t.c("dp_type"), "0") if dp else "0",
                mk.n("dpTemplateLinking", t.c("dp_link"), "0") if dp else "0", NUM(t["udc_cheques"], 0), "0", "0",
                DT(t.c("ext_expiry")), DT(t.c("dp_last_due")) if dp else "NULL", DT(t.c("dp_next_due")) if dp else "NULL",
                DT(t.c("dp_initial")) if dp else "NULL", DT(t.c("dp_last_recv")) if dp else "NULL",
                DT(t.c("dp_last")) if dp else "NULL"]))

        # ---- guarantors / RMs / fees
        for r in guars:
            v = f"v_guar_id_{r['k']}"
            g_contact = self.encd(self.enc(r, "contact", "contact_enc", "Guarantor Contact No"),
                                  r["contact"], "Guarantor Contact No")
            L.append(ins("lim_sub_guarantor_details", [
                v, "v_proposal_id", "NULL", "NULL", "0", mk.q("guarantorType", r.c("guar_type")),
                mk.q("guaranteeNature", r.c("nature")), Q(r["name"]), g_contact, Q(r["email"]), Q(r["address"]),
                NUM(r["amount"]), DT(r.c("expiry")), "NULL", Q(r["remarks"]), FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW,
                mk.q("relnPriBorrower", r.c("relation")), mk.q("personalCorpGuarantee", r.c("corp")), "0", "0"]))
            L.append(fmap("lim_guarantor_details", v if len(guars) > 1 else "0", v))
        for r in rms:
            v = f"v_rm_id_{r['k']}"
            L.append(ins("lim_sub_rm_details", [
                v, "v_proposal_id", "NULL", Q(r["emp"]), Q(r["name"]), Q(r["contact"]), Q(r["email"]), "NULL",
                Q(r["remarks"]), FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, mk.q("rmBranchAdr", r.c("branch")), "0", "0"]))
            L.append(fmap("lim_rm_details", v if len(rms) > 1 else "0", v))
        for r in fees:
            v = f"v_fee_id_{r['k']}"
            L.append(ins("lim_sub_fee_details", [
                v, "NULL", "v_proposal_id", mk.q("feeType", r.c("fee_type")), mk.q("feeUnit", r.c("fee_unit")),
                NUM(r["unit_value"]), NUM(r["pct"], 2, "NULL", "NULL"), NUM(r["amount"]), NUM(r["gst"]), NUM(r["total"]),
                Q(r["remarks"]), FROM, TO, "0", AWF, "0", "1", "1", NOW, NOW, "0", "0"]))
            L.append(fmap("lim_fee_details", v if len(fees) > 1 else "0", v))

        # ---- SCC + release (100% released)
        if scc_on:
            scc_ids = " || ',' || ".join(f"CAST(v_scc_fac_id_{t['N']} AS VARCHAR)" for t in txns)
            rel_ids = " || ',' || ".join(f"CAST(v_rel_fac_id_{t['N']} AS VARCHAR)" for t in txns)
            L.append(ins("lim_scc_details", ["v_scc_id", "v_proposal_id", scc_ids, "NULL", FROM, TO, "NULL", "0", "1",
                                             "0", "1", "1", AWF, NOW, NOW]))
            L.append(ins("lim_release_details", ["v_rel_id", "v_proposal_id", rel_ids, "NULL", FROM, TO, "NULL", "0",
                                                 "1", "0", "1", "1", AWF, NOW, NOW]))
            for t in txns:
                gross = NUM(t["gross"])
                relsum = f2(t["Q"] + t["R"])
                cur = release_amt(t)                      # CURRENT_RELEASE_AMT: sanctioned amount by is_fungible
                avail = f2((value(t["gross"]) or 0) - t["Q"] - t["R"])
                L.append(ins("lim_scc_facility_details", [
                    f"v_scc_fac_id_{t['N']}", "v_scc_id", "v_proposal_id", f"v_fac_id_{t['N']}", gross, "NULL", gross,
                    "0.00", gross, FROM, gross, FROM, "1", "1", "'1'", "0", "NULL", FROM, TO, "NULL", "0", "0", "1", "1",
                    "1", AWF, NOW, NOW, "'[]'", "NULL"]))
                self.release_rows.append(release_entry(
                    T(prim["ucic"]) if prim else "", "" if t["Kc"] == "" else f"{t['Kc']}{t['L']}",
                    T(t["cif"]), "null" if cur.startswith("NULL") else cur))
                L.append(ins("lim_release_scc_facility_details", [
                    f"v_rel_fac_id_{t['N']}", f"v_scc_fac_id_{t['N']}", "v_scc_id", "v_proposal_id", gross, "NULL",
                    relsum, cur, FROM, avail, avail, relsum, FROM, "1", "0", "NULL", FROM, TO, "NULL", "0", "0", "1",
                    "1", "1", AWF, NOW, NOW, gross, "v_rel_id"]))

        L += [f"    RAISE NOTICE '{Aq}: LOADED, proposal_id = %', v_proposal_id;", "  END;", "END", "$load$;"]
        return L

    # ------------------------------------------------------------ run
    def validate(self, ctl):
        """Dry run of EVERY proposal, also those blocked by Control: collects UNMAPPED / BAD DATE / BAD AMOUNT cells,
        writes nothing - so the first run already reports all problems (Control + data) in one error file."""
        for g, n, st in ctl:
            if st == "OK":
                self.block(g, n)
            else:
                try:
                    self.block(g, n)
                except (ValueError, IndexError, KeyError, TypeError, AttributeError):
                    pass                      # already blocked by Control; keep whatever errors were collected

    def write(self, out_path: str, ctl, skip: set[str], release_json: str):
        """Writes the DO blocks of every proposal that passed Control and is not in `skip`, and the release
        JSON (streamed, one key per Appl Ref No): one entry per transaction facility inserted into
        lim_release_scc_facility_details."""
        n_blocks = n_ins = n_rel = n_keys = 0
        tmp, tmp_js = out_path + ".tmp", release_json + ".tmp"
        with open(tmp, "w", encoding="utf-8", newline="\n") as fh, \
                open(tmp_js, "w", encoding="utf-8", newline="\n") as fj:
            fh.write(HEADER + "\n")
            fj.write("{")
            first = True
            for g, n, st in ctl:
                if st != "OK" or g["key"] in skip:
                    continue
                lines = self.block(g, n)
                fh.write("\n".join(lines) + "\n")
                if self.release_rows:
                    fj.write(("\n" if first else ",\n") + f"  {json.dumps(g['A'], ensure_ascii=False)}: [\n"
                             + ",\n".join(self.release_rows) + "\n  ]")
                    first = False
                    n_keys += 1
                n_rel += len(self.release_rows)
                n_blocks += 1
                n_ins += sum(1 for x in lines if x.startswith("    INSERT INTO"))
            fj.write("}\n" if first else "\n}\n")
        os.replace(tmp, out_path)                     # no half-written files on failure
        os.replace(tmp_js, release_json)
        return n_blocks, n_ins, n_rel, n_keys


# ============================================================================ report
def write_report(path, gen, ctl, n_blocks, n_ins, notes, src, skip, sql_written, err_path, choice="yes"):
    gd_keys = {g["key"] for g in gen.d["GD"]}
    orphan = {s: sum(1 for r in gen.d[s] if r["key"] not in gd_keys) for s in ("CD", "CL", "PL", "TL", "RM", "FE", "GU")}
    lines = [f"Limit setup DO_SQL report - {dt.datetime.now():%Y-%m-%d %H:%M} - {src}", "",
             ("do_sql NOT created - see the error report" if not sql_written else
              "FORCE: proposals with UNMAPPED / BAD DATE values included (written as NULL)" if choice == "force"
              else ""),
             f"Proposals generated : {n_blocks}", f"Proposals NOT generated : {len(ctl) - n_blocks}",
             f"Error report        : {err_path} ({len(ERRORS.rows)} rows)",
             f"INSERT statements   : {n_ins}",
             f"UNMAPPED values found : {sum(gen.tally_unmapped.values())}",
             f"BAD DATE values     : {sum(TALLY.bad_dates.values())}", ""]
    if gen.not_encrypted:
        lines += ["NOT ENCRYPTED (no --aes-key / ECLMS_AES_KEY): " +
                  ", ".join(f"{k} x{v}" for k, v in gen.not_encrypted.items()), ""]
    lines += ["Rows whose Appl Ref No is not in General Details (ignored): " +
              ", ".join(f"{s}={v}" for s, v in orphan.items()), ""]
    if notes:
        lines += ["INPUT NOTES:"] + [f"  {x}" for x in notes] + [""]
    lines += ["NOT GENERATED:"]
    lines += [f"  {g['A']}  (General Details row {g['_row']}): {st if st != 'OK' else 'ignored - see error report'}"
              for g, n, st in ctl if st != "OK" or g["key"] in skip] or ["  none"]
    lines += ["", "UNMAPPED master values (written as NULL / 0 - add the label to the master key file):"]
    lines += [f"  {f:24} {lab!r:50} x{c}" for (f, lab), c in sorted(gen.tally_unmapped.items(), key=lambda x: (-x[1], x[0]))] or ["  none"]
    lines += ["", "BAD DATES:"] + ([f"  {d!r} x{c}" for d, c in TALLY.bad_dates.most_common()] or ["  none"])
    lines += ["", "STATUS PER PROPOSAL (Control):", f"  {'Appl Ref No':20} Cust CL Par Txn RM Fee Guar  Status"]
    for g, n, st in ctl:
        st2 = "ERRORS - see error report" if st == "OK" and g["key"] in skip else st
        lines.append(f"  {g['A']:20} {n['CD']:4} {n['CL']:2} {n['PL']:3} {n['TL']:3} {n['RM']:2} {n['FE']:3} {n['GU']:4}  {st2}")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")


ERROR_COLUMNS = ["Sheet Name", "Appl Ref No", "Column Name", "Row Id", "Error Type", "Error"]
KIND_ORDER = {"CONTROL": 0, "UNMAPPED": 1, "BAD DATE": 2, "ROW IGNORED": 3}


def write_error_report(path: str):
    """CSV (opens in Excel): one row per offending cell, sorted by sheet order, Appl Ref No, row."""
    order = {SHEET_META.get(k, (k,))[0]: i for i, k in enumerate(SHEETS)}
    rows = sorted(ERRORS.rows, key=lambda r: (KIND_ORDER.get(r[5], 9), order.get(r[0], 99), r[1],
                                              r[3] if isinstance(r[3], int) else 0, r[2]))
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(ERROR_COLUMNS)
        w.writerows((r[0], r[1], r[2], r[3], r[5], r[4]) for r in rows)     # Error Type before Error


def print_error_summary(ctl, n_bad: int, err_path: str, limit: int = 15):
    print(f"\n{len(ERRORS.rows)} error(s) in {n_bad} of {len(ctl)} proposal(s). Full list: {err_path}")
    blocked = [(g, st) for g, n, st in ctl if st != "OK"]
    print(f"\nCONTROL - {len(blocked)} proposal(s) blocked (same checks as the Control sheet):")
    for sh, ref, col, row, msg, kind in ERRORS.rows:
        if ref == "ALL":
            print(f"  {sh} / {col}: {msg}")
    if blocked:
        print(f"  {'Appl Ref No':20} {'Row':>5}  Status")
        for g, st in blocked[:40]:
            print(f"  {g['A']:20} {g['_row']:>5}  {st}")
        if len(blocked) > 40:
            print(f"  ... {len(blocked) - 40} more in {err_path}")
    else:
        print("  none")
    other = Counter((r[5], r[0], r[2], r[4]) for r in ERRORS.rows if r[5] != "CONTROL")
    print(f"\nUNMAPPED / BAD DATE / IGNORED ROWS - {sum(other.values())} cell(s):")
    if other:
        print("  Count  Sheet / Column / Error")
        for (kind, sh, col, msg), c in other.most_common(limit):
            print(f"  {c:5}  {sh} / {col} / {msg}")
        if len(other) > limit:
            print(f"  ... {len(other) - limit} more kinds in {err_path}")
    else:
        print("  none")
    print()


CHOICES = {"y": "yes", "yes": "yes", "n": "no", "no": "no", "f": "force", "force": "force"}


def ask_choice(question: str, preset: str | None) -> str:
    """Returns 'yes', 'no' or 'force'."""
    if preset is not None:
        print(f"{question} {preset} (from command line)")
        return preset
    if not sys.stdin.isatty():
        print(f"{question} -> no terminal to answer; treated as NO (use --yes, --force or --no to decide without asking)")
        return "no"
    while True:
        try:
            ans = input(f"{question} (yes/no/force): ").strip().lower()
        except EOFError:
            return "no"
        if ans in CHOICES:
            return CHOICES[ans]
        print("Please type yes, no or force.")


# ============================================================================ CLI
def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate DO_SQL (PostgreSQL DO blocks) from the applicant limit workbook.")
    ap.add_argument("data_xlsx", nargs="?", help="path of the applicant workbook (compulsory)")
    ap.add_argument("master_key_csv", nargs="?", help="path of the master key file (compulsory)")
    ap.add_argument("out_sql", nargs="?", default="OUTPUT/do_sql.sql")
    ap.add_argument("--report", help="report path (default: <out>_report.txt)")
    ap.add_argument("--aes-key", default=os.environ.get("ECLMS_AES_KEY"),
                    help="AES key for PAN/GSTN/Aadhaar/guarantor contact (default: env ECLMS_AES_KEY; none = not encrypted)")
    ap.add_argument("--hold", action="append", default=[], metavar="APPL_REF_NO", help="hold a proposal back (repeatable)")
    ap.add_argument("--errors", help="error report path (default: <out>_errors.csv)")
    ap.add_argument("--release-json", help="release JSON path (default: <out>_release.json)")
    ap.add_argument("--pgsql-out", help="do_pgsql path (default: do_pgsql.pgsql next to the do_sql file)")
    yn = ap.add_mutually_exclusive_group()
    yn.add_argument("--yes", dest="answer", action="store_const", const="yes",
                    help="if errors are found, create do_sql without the proposals that have errors (no prompt)")
    yn.add_argument("--force", dest="answer", action="store_const", const="force",
                    help="if errors are found, create do_sql with every proposal that passes the Control checks; "
                         "UNMAPPED / BAD DATE values are written as NULL (no prompt)")
    yn.add_argument("--no", dest="answer", action="store_const", const="no",
                    help="if errors are found, do not create do_sql (no prompt)")
    for f, d in Config.__dataclass_fields__.items():
        ap.add_argument("--" + f.replace("_", "-"), default=d.default, help=f"Config {f.upper()} (default {d.default})")
    a = ap.parse_args(argv)
    if a.data_xlsx is None or a.master_key_csv is None:
        ap.error("all arguments are compulsory - you have to pass both paths: the applicant workbook and the "
                 f"master key file, e.g.  python {os.path.basename(sys.argv[0])} applicant.xlsx master_key.csv")
    cfg = Config(**{f: getattr(a, f) for f in Config.__dataclass_fields__})
    if cfg.release_mode.strip().upper() not in ("FULL", "NONE"):
        ap.error("--release-mode must be FULL or NONE")

    for f in (a.data_xlsx, a.master_key_csv):
        if not os.path.isfile(f):
            ap.error(f"file not found: {f}")
    t0 = time.perf_counter()
    notes: list[str] = []
    data = read_workbook(a.data_xlsx, notes)
    mk = MasterKeys(a.master_key_csv)
    print(f"Master keys: {mk.summary}")
    aes = Aes(a.aes_key) if a.aes_key else None
    gen = Generator(data, mk, cfg, aes, set(a.hold))
    base = os.path.splitext(a.out_sql)[0]
    report = a.report or base + "_report.txt"
    err_path = a.errors or base + "_errors.csv"
    rel_path = a.release_json or base + "_release.json"
    sql_name = os.path.basename(a.out_sql)
    pg_name = (os.path.splitext(sql_name.replace("do_sql", "do_pgsql"))[0] if "do_sql" in sql_name
               else os.path.splitext(sql_name)[0] + "_pgsql") + ".pgsql"
    pg_path = a.pgsql_out or os.path.join(os.path.dirname(a.out_sql), pg_name)
    for p in (a.out_sql, report, err_path, rel_path, pg_path):          # create the OUTPUT folder
        os.makedirs(os.path.dirname(p) or ".", exist_ok=True)

    # 1. checks: Control + a dry run of every proposal (UNMAPPED values, BAD DATES)
    TALLY.unmapped.clear(); TALLY.bad_dates.clear()
    ERRORS.enabled = True
    ctl = gen.control()
    gen.validate(ctl)
    gen.tally_unmapped = Counter(TALLY.unmapped)
    bad_dates = Counter(TALLY.bad_dates)
    write_error_report(err_path)
    skip = {g["key"] for g in gen.d["GD"]} if ERRORS.block_all else set(ERRORS.bad_refs)
    n_bad = sum(1 for g, n, st in ctl if g["key"] in skip)
    n_ok = len(ctl) - n_bad

    n_control = sum(1 for g, n, st in ctl if st != "OK")          # blocked by a Control check
    n_force = len(ctl) - n_control

    # 2. decide: yes = only error-free proposals; force = every proposal that passes Control; no = nothing
    choice = "yes"
    if ERRORS.rows:
        print_error_summary(ctl, n_bad, err_path)
        print(f"  yes   -> {a.out_sql} with the {n_ok} proposal(s) without any error")
        print(f"  force -> {a.out_sql} with the {n_force} proposal(s) without a CONTROL error "
              f"(UNMAPPED / BAD DATE values written as NULL); {n_control} left out")
        print(f"  no    -> {a.out_sql} is not created")
        choice = ask_choice("Create do_sql?", a.answer)
    create = choice != "no"
    if choice == "force":
        skip = set()                      # write() still leaves out every proposal whose Control status is not OK

    # 3. write
    n_blocks = n_ins = n_rel = n_keys = 0
    if create:
        ERRORS.enabled = False
        n_blocks, n_ins, n_rel, n_keys = gen.write(a.out_sql, ctl, skip, rel_path)
        shutil.copyfile(a.out_sql, pg_path)           # do_pgsql: same DO blocks, written whenever do_sql is
    TALLY.unmapped.clear(); TALLY.unmapped.update(gen.tally_unmapped)
    TALLY.bad_dates.clear(); TALLY.bad_dates.update(bad_dates)
    write_report(report, gen, ctl, n_blocks, n_ins, notes, os.path.basename(a.data_xlsx), skip, create, err_path,
                 choice)
    if create:
        if choice == "force" and ERRORS.rows:
            print("FORCE: proposals with UNMAPPED / BAD DATE values are included - those columns are NULL "
                  "(search the file for 'UNMAPPED' / 'BAD DATE').")
        print(f"{a.out_sql}: {n_blocks} DO blocks, {n_ins} INSERTs; {len(ctl) - n_blocks} proposal(s) left out "
              f"(errors: {err_path}, report: {report}); {time.perf_counter() - t0:.1f}s")
        print(f"{rel_path}: {n_rel} released transaction facilities in {n_keys} proposal(s)")
        print(f"{pg_path}: same {n_blocks} DO blocks as {a.out_sql}")
    else:
        print(f"{a.out_sql} NOT created. Fix the rows in {err_path} and run again.")
        if os.path.exists(a.out_sql):
            print(f"Note: {a.out_sql} from an earlier run still exists and was not changed.")
    if gen.not_encrypted:
        print("WARNING: PAN/GSTN/Aadhaar/guarantor contact not encrypted - pass --aes-key or set ECLMS_AES_KEY", file=sys.stderr)
    for x in notes:
        print("note:", x, file=sys.stderr)
    return 0 if create else 2


if __name__ == "__main__":
    sys.exit(main())
