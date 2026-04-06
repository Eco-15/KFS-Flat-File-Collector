#!/usr/bin/env python3
"""
KFS Labor Ledger Collector Flat File Converter
Converts an LLCP Excel template (.xlsm) to a fixed-width flat file (.txt)
for KFS Labor Ledger batch upload.

Output: one 295-char record per data row, CRLF line endings, no header/trailer.
"""

import sys
import argparse
import openpyxl
from pathlib import Path
from datetime import datetime, date

# ─── Record length constant ───────────────────────────────────────────────────
LL_ENTRY_LENGTH = 295

# ─── Institution defaults (adjust if chart/origin code differ) ────────────────
CHART_CODE   = 'UC'
ORIGIN_CODE  = 'MF'
BALANCE_TYPE = 'AC'
OBJECT_TYPE  = 'EX'


# ─── Formatting helpers ───────────────────────────────────────────────────────

def _str(value):
    """Convert cell value to clean string, stripping float .0 suffix."""
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def left(value, width):
    """Left-justify in fixed-width field, truncate if too long."""
    s = _str(value)
    return s[:width].ljust(width)


def zpad(value, width):
    """Numeric value zero-padded to fixed width (e.g. '1' → '001')."""
    s = _str(value)
    return s[:width].zfill(width)


def fmt_date(value):
    """Format datetime/date/string as YYYY-MM-DD."""
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, date):
        return value.strftime('%Y-%m-%d')
    return str(value)[:10]


def fmt_amount(value):
    """Format transaction amount as 20-char zero-padded decimal (2 places)."""
    return f'{float(value):020.2f}'


# ─── Record builder ───────────────────────────────────────────────────────────

def build_ll_entry(header, data_row, upload_date):
    """
    Build a 295-char Labor Ledger entry record.

    Excel Entry sheet layout:
      Row 3 (header):
        col A (0):  Fiscal Year
        col B (1):  Fiscal Period
        col C (2):  Pay Period End Date
        col D (3):  Pay Check Date
        col K (10): Payroll Fiscal Year (current/default)
        col L (11): Payroll Fiscal Period

      Rows 7+ (data):
        col A (0):  Line Number (skip non-numeric)
        col B (1):  Account Number
        col C (2):  Object Code
        col D (3):  Document Number
        col E (4):  Position Number (Employee Number)
        col F (5):  Employee ID
        col G (6):  CoreCT RCD
        col K (10): Debit/Credit ('D' or 'C')
        col L (11): Amount
        col M (12): Doc Type (e.g. 'PAYR')
        col N (13): Description
        col O (14): Payroll Fiscal Year (line-specific; blank → use header col K)
    """
    # Header fields
    fiscal_year       = header[0]
    fiscal_period     = header[1]
    pay_period_end    = header[2]
    pay_check_date    = header[3]
    payroll_fy_header = header[10]
    payroll_period    = header[11]

    # Data row fields
    account_num  = data_row[1]
    object_code  = data_row[2]
    doc_num      = data_row[3]
    position_num = data_row[4]
    employee_id  = data_row[5]
    corect_rcd   = data_row[6]
    debit_credit = data_row[10]
    amount       = data_row[11]
    doc_type     = data_row[12]
    description  = data_row[13]
    payroll_fy   = data_row[14]

    # Use header payroll fiscal year when line-specific value is absent
    if payroll_fy is None or _str(payroll_fy) == '':
        payroll_fy = payroll_fy_header

    line = ''.join([
        # ── Standard LL header fields ─────────────────────────────────────────
        left(fiscal_year,    4),   # 1–4:    Fiscal Year                   (4)
        CHART_CODE,                # 5–6:    Chart of Accounts Code         (2)
        left(account_num,    7),   # 7–13:   Account Number                (7)
        '-----',                   # 14–18:  Sub-Account (blank = dashes)   (5)
        left(object_code,    4),   # 19–22:  Object Code                   (4)
        '---',                     # 23–25:  Sub-Object Code (blank)        (3)
        BALANCE_TYPE,              # 26–27:  Balance Type                  (2)
        OBJECT_TYPE,               # 28–29:  Object Type                   (2)
        zpad(fiscal_period,  2),   # 30–31:  Fiscal Accounting Period       (2)
        left(doc_type,       4),   # 32–35:  Document Type                 (4)
        ORIGIN_CODE,               # 36–37:  Origin Code                   (2)
        left(doc_num,       14),   # 38–51:  Document Number               (14)
        ' ' * 5,                   # 52–56:  Transaction Line Seq Number    (5)
        # ── Payroll-specific fields ───────────────────────────────────────────
        left(position_num,   6),   # 57–62:  Position Number               (6)
        ' ' * 12,                  # 63–74:  Blank pad                     (12)
        left(description,   40),   # 75–114: Description                   (40)
        '+',                       # 115:    Amount Sign (always positive)   (1)
        fmt_amount(amount),        # 116–135: Transaction Amount            (20)
        left(debit_credit,   1),   # 136:    Debit/Credit Code              (1)
        fmt_date(pay_check_date),  # 137–146: Pay Check Date               (10)
        # ── Reference fields (blank for LL) ──────────────────────────────────
        ' ' * 10,                  # 147–156: Org Document Number          (10)
        ' ' * 10,                  # 157–166: Project Code                 (10)
        ' ' * 8,                   # 167–174: Org Reference ID              (8)
        ' ' * 4,                   # 175–178: Ref Document Type             (4)
        ' ' * 2,                   # 179–180: Ref Origin Code               (2)
        ' ' * 14,                  # 181–194: Ref Document Number          (14)
        # ── LL trailing fields ────────────────────────────────────────────────
        'N',                       # 195:    Encumbrance Update Code         (1)
        upload_date,               # 196–205: Upload/Processing Date        (10)
        fmt_date(pay_period_end),  # 206–215: Pay Period End Date           (10)
        ' ' * 9,                   # 216–224: Blank pad                     (9)
        left(payroll_fy,     4),   # 225–228: Payroll Fiscal Year           (4)
        zpad(payroll_period, 2),   # 229–230: Payroll Fiscal Period         (2)
        left(employee_id,    6),   # 231–236: Employee ID                  (6)
        ' ' * 5,                   # 237–241: Blank pad                     (5)
        zpad(corect_rcd,     3),   # 242–244: CoreCT RCD                   (3)
        ' ' * 6,                   # 245–250: Blank pad                     (6)
        '0000',                    # 251–254: Constant                      (4)
        ' ' * 41,                  # 255–295: Trailing blank pad            (41)
    ])

    assert len(line) == LL_ENTRY_LENGTH, \
        f"LL entry line length {len(line)} != expected {LL_ENTRY_LENGTH}"
    return line


# ─── Main conversion ──────────────────────────────────────────────────────────

def convert(input_path, output_path=None):
    input_path = Path(input_path)
    if output_path is None:
        output_path = input_path.with_suffix('.txt')
    output_path = Path(output_path)

    print(f"Reading:  {input_path}")
    wb = openpyxl.load_workbook(str(input_path), keep_vba=True, data_only=True)
    ws = wb['Entry']

    all_rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True))

    # Row 3 (index 2) = header metadata
    header = all_rows[2]

    # Upload date = today (YYYY-MM-DD)
    upload_date = datetime.today().strftime('%Y-%m-%d')

    # Rows 7+ (index 6+) = LL entry data; skip non-numeric line numbers
    ll_lines = []
    for row in all_rows[6:]:
        if row[0] is None or not isinstance(row[0], (int, float)):
            continue
        ll_lines.append(build_ll_entry(header, row, upload_date))

    # Write with CRLF line endings (KFS batch upload requirement)
    output_path.write_bytes(
        b'\r\n'.join(line.encode('ascii') for line in ll_lines) + b'\r\n'
    )

    print(f"Written:  {output_path}")
    print(f"  LL entry records: {len(ll_lines)}")
    print(f"  Upload date:      {upload_date}")
    return str(output_path)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description='Convert LLCP Excel template (.xlsm) to KFS Labor Ledger flat file (.txt)'
    )
    parser.add_argument('input', help='Path to input .xlsm file')
    parser.add_argument('--output', '-o',
                        help='Output .txt path (default: same directory, .txt extension)')
    args = parser.parse_args()

    try:
        convert(args.input, args.output)
    except AssertionError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(1)
