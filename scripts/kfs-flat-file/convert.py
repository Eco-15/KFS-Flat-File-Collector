#!/usr/bin/env python3
"""
KFS Collector Flat File Converter
Converts a KFS Collector Flat File Excel template (.xlsm) to a fixed-width flat file (.txt)

Output format (matches KFS batch upload spec):
  Header  Record: 172 chars
  GL Entry Records: 187 chars each
  Trailer Record:  101 chars
"""

import sys
import argparse
import openpyxl
from pathlib import Path
from datetime import datetime, date

# ─── Record length constants ──────────────────────────────────────────────────
HEADER_LENGTH  = 172
GL_ENTRY_LENGTH = 187
TRAILER_LENGTH  = 101

# ─── Institution defaults (adjust if chart/campus code differ) ────────────────
CHART_CODE  = 'UC'
CAMPUS_CODE = '01'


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
    """Numeric value zero-padded to fixed width (e.g. period '5' → '05')."""
    s = _str(value)
    return s[:width].zfill(width)


def fmt_date(value):
    """Format datetime/date as YYYY-MM-DD."""
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    if isinstance(value, date):
        return value.strftime('%Y-%m-%d')
    return str(value)[:10]


def fmt_amount(value):
    """Format transaction amount as 20-char zero-padded decimal (2 places)."""
    return f'{float(value):020.2f}'


# ─── Record builders ──────────────────────────────────────────────────────────

def build_header(row):
    """
    Build the 172-char header record from Excel Entry sheet row 3 (index 2).
    Columns: dept_name(A), org_code(B), contact_person(C), phone(D),
             email(E), address(F), fiscal_year(G), date(H), batch_seq(I)
    """
    dept_name     = row[0]   # A: Department Name
    org_code      = row[1]   # B: Organization Code
    contact_person = row[2]  # C: Department Contact Person
    contact_phone  = row[3]  # D: Department Contact Phone
    email          = row[4]  # E: Email
    address        = row[5]  # F: Campus Mailing Address
    fiscal_year    = row[6]  # G: Header Fiscal Year
    entry_date     = row[7]  # H: Date
    batch_seq      = row[8]  # I: Batch Sequence Number

    line = ''.join([
        left(fiscal_year,    4),   # Field 1:  Fiscal Year            (4)
        left(CHART_CODE,     2),   # Field 2:  Chart of Accounts Code  (2)
        left(org_code,       4),   # Field 3:  Organization Code       (4)
        ' ' * 5,                   # Field 4:  5 blank spaces          (5)
        fmt_date(entry_date),      # Field 5:  Transmission Date      (10)
        'HD',                      # Field 6:  Sequence Prefix         (2)
        left(batch_seq,      1),   # Field 7:  Sequence                (1)
        left(email,         40),   # Field 8:  Email Address          (40)
        left(contact_person,30),   # Field 9:  Dept Contact Person    (30)
        left(dept_name,     30),   # Field 10: Department Name        (30)
        left(address,       30),   # Field 11: Campus Mailing Address (30)
        CAMPUS_CODE,               # Field 12: Campus Code             (2)
        left(contact_phone, 10),   # Field 13: Dept Contact Phone     (10)
        ' ' * 2,                   # Field 14: 2 blank spaces          (2)
    ])

    assert len(line) == HEADER_LENGTH, \
        f"Header record length {len(line)} != expected {HEADER_LENGTH}"
    return line, entry_date


def build_gl_entry(row, entry_date):
    """
    Build a 187-char GL entry record from an Excel data row.
    Columns (0-indexed): line_num(A=0), fiscal_year(B=1), period(C=2),
      account(D=3), sub_account(E=4), object_code(F=5), sub_object(G=6),
      object_type(H=7), debit_credit(I=8), amount(J=9), description(K=10),
      enc_update(L=11), origin_code(M=12), doc_type(N=13), doc_num(O=14),
      balance_type(P=15), ref_origin(Q=16), ref_doc_type(R=17), ref_doc_num(S=18)
    """
    fiscal_year   = row[1]
    fiscal_period = row[2]
    account_num   = row[3]
    sub_account   = row[4]
    object_code   = row[5]
    sub_object    = row[6]
    object_type   = row[7]
    debit_credit  = row[8]
    amount        = row[9]
    description   = row[10]
    enc_update    = row[11]
    origin_code   = row[12]
    doc_type      = row[13]
    doc_num       = row[14]
    balance_type  = row[15]
    ref_origin    = row[16]
    ref_doc_type  = row[17]
    ref_doc_num   = row[18]

    line = ''.join([
        left(fiscal_year,   4),    # Field 1:  Fiscal Year              (4)
        left(CHART_CODE,    2),    # Field 2:  Chart of Accounts Code    (2)
        left(account_num,   7),    # Field 3:  Account Number            (7)
        left(sub_account,   5),    # Field 4:  Sub-Account               (5)
        left(object_code,   4),    # Field 5:  Object Code               (4)
        left(sub_object,    3),    # Field 6:  Sub-Object Code           (3)
        left(balance_type,  2),    # Field 7:  Balance Type              (2)
        left(object_type,   2),    # Field 8:  Object Type               (2)
        zpad(fiscal_period, 2),    # Field 9:  Fiscal Accounting Period  (2)
        left(doc_type,      4),    # Field 10: Document Type             (4)
        zpad(origin_code,   2),    # Field 11: Origin Code               (2)
        left(doc_num,      14),    # Field 12: Document Number          (14)
        ' ' * 5,                   # Field 13: Sequence Number           (5)
        left(description,  40),    # Field 14: Description              (40)
        ' ',                       # Field 15: Sign                      (1)
        fmt_amount(amount),        # Field 16: Transaction Dollar Amount(20)
        left(debit_credit,  1),    # Field 17: Debit/Credit Code         (1)
        fmt_date(entry_date),      # Field 32: Transaction Date         (10)
        ' ' * 10,                  # Field 33: Org Document Number      (10)
        ' ' * 10,                  # Field 34: Project Code             (10)
        ' ' * 8,                   # Field 35: Org Reference ID          (8)
        left(ref_doc_type,  4),    # Field 36: Ref Document Type Code    (4)
        zpad(ref_origin,    2),    # Field 37: Ref Origin Code           (2)
        left(ref_doc_num,  14),    # Field 38: Ref Document Number      (14)
        ' ' * 10,                  # Field 39: Reversal Date            (10)
        left(enc_update,    1),    # Field 40: Encumbrance Update Code   (1)
    ])

    assert len(line) == GL_ENTRY_LENGTH, \
        f"GL entry line length {len(line)} != expected {GL_ENTRY_LENGTH}"
    return line


def build_trailer(record_count, total_amount):
    """
    Build the 101-char trailer record.
    Layout: 25 blanks + 'TL' + 19 blanks + 5-char count + blanks + amount
    The blank padding before the amount is dynamic so total = 101 chars.
    """
    count_str  = str(record_count).zfill(5)
    amount_str = f'{total_amount:.2f}'

    fixed = ' ' * 25 + 'TL' + ' ' * 19 + count_str   # 51 chars
    pad   = TRAILER_LENGTH - len(fixed) - len(amount_str)

    line = fixed + ' ' * pad + amount_str

    assert len(line) == TRAILER_LENGTH, \
        f"Trailer record length {len(line)} != expected {TRAILER_LENGTH}"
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

    # Row 3 (index 2) = header data
    header_row   = all_rows[2]
    header_line, entry_date = build_header(header_row)

    # Rows 7+ (index 6+) = GL entry data; skip blanks and header rows
    gl_lines = []
    total_amount = 0.0
    for row in all_rows[6:]:
        if row[0] is None or not isinstance(row[0], (int, float)):
            continue
        gl_lines.append(build_gl_entry(row, entry_date))
        total_amount += float(row[9])

    trailer_line = build_trailer(len(gl_lines), total_amount)

    output_lines = [header_line] + gl_lines + [trailer_line]
    output_path.write_text('\n'.join(output_lines), encoding='utf-8')

    print(f"Written:  {output_path}")
    print(f"  Header record:    1")
    print(f"  GL entry records: {len(gl_lines)}")
    print(f"  Trailer record:   1")
    print(f"  Total lines:      {len(output_lines)}")
    print(f"  Total amount:     {total_amount:.2f}")
    return str(output_path)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description='Convert KFS Collector Flat File (.xlsm) to fixed-width flat file (.txt)'
    )
    parser.add_argument('input',  help='Path to input .xlsm file')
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
