#!/usr/bin/env python3
"""
Excel to PostgreSQL loader (COPY based)

Reads every sheet of an Excel file (.xls, .xlsx, .xlsm), creates one table per
sheet and loads the rows with COPY ... FROM STDIN, which is much faster than
row-by-row INSERTs. Compatible with PostgreSQL 9.5.

All columns are created as TEXT; cell values are stored as they appear
in Excel (empty cells become NULL).
"""

import datetime
import io
import os
import re
import sys
from pathlib import Path

import pandas as pd
import psycopg2
from psycopg2 import sql


def clean_name(name, prefix):
    """Make a PostgreSQL-friendly identifier: lowercase, [a-z0-9_] only."""
    clean = ''.join(c if c.isalnum() else '_' for c in str(name))
    clean = re.sub(r'_+', '_', clean).strip('_').lower()
    if clean and clean[0].isdigit():
        clean = prefix + clean
    return clean


def unique_column_names(columns):
    names, seen = [], {}
    for col in columns:
        name = clean_name(col, 'col_') or 'unnamed_col'
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 0
        names.append(name)
    return names


def is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def number_to_text(value):
    """
    Number -> text as Excel shows it: whole numbers without '.0', others with
    up to 15 significant digits (0.30000000000000004 -> 0.3).
    """
    if isinstance(value, int) or value.is_integer():
        return str(int(value))
    return f'{value:.15g}'


def is_empty(v):
    if v is None:
        return True
    if isinstance(v, str):
        return not v.strip()
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def as_text(v):
    if is_number(v):
        return number_to_text(v)
    if isinstance(v, datetime.datetime):
        if v.time() == datetime.time(0):
            return v.strftime('%Y-%m-%d')
        return v.strftime('%Y-%m-%d %H:%M:%S')
    return str(v).replace('\x00', '').strip()


def convert_column(series):
    """
    Return the column's values as text (or None for NULL), ready for COPY.
    The sheet is read with dtype=object, so each value is what the cell holds:
    text is kept as is, numbers are written without a trailing '.0', and
    dates as YYYY-MM-DD (or YYYY-MM-DD HH:MM:SS when they have a time).
    """
    return [None if is_empty(v) else as_text(v) for v in series]


def load_sheet(cursor, table_name, df):
    """Create table_name (dropping it first) and COPY the DataFrame into it."""
    df = df.dropna(how='all')          # skip completely empty rows
    if df.empty:
        print("  ⚠ Sheet is empty, skipping")
        return

    columns = unique_column_names(df.columns)
    data = {}
    column_defs = []
    for original, name in zip(df.columns, columns):
        data[name] = convert_column(df[original])
        column_defs.append(sql.SQL('{} TEXT').format(sql.Identifier(name)))
    print(f"  Columns (TEXT): {', '.join(columns)}")

    cursor.execute(sql.SQL('DROP TABLE IF EXISTS {}').format(sql.Identifier(table_name)))
    cursor.execute(sql.SQL('CREATE TABLE {} ({})').format(
        sql.Identifier(table_name), sql.SQL(', ').join(column_defs)))

    # Build the CSV in memory: None -> empty unquoted field -> NULL
    buffer = io.StringIO()
    pd.DataFrame(data).to_csv(buffer, index=False, header=False)
    buffer.seek(0)

    copy_query = sql.SQL('COPY {} ({}) FROM STDIN WITH (FORMAT csv)').format(
        sql.Identifier(table_name),
        sql.SQL(', ').join(map(sql.Identifier, columns)))
    cursor.copy_expert(copy_query.as_string(cursor), buffer)

    print(f"  ✓ {table_name}: {cursor.rowcount} rows loaded\n")


def excel_engine(path):
    """Use the much faster calamine reader when it is installed."""
    try:
        import python_calamine  # noqa: F401
        return 'calamine'
    except ImportError:
        return None   # pandas default: openpyxl for xlsx, xlrd for xls


def process_excel_file(excel_path, conn_params):
    excel_path = Path(excel_path)
    if not excel_path.exists():
        print(f"Error: File '{excel_path}' not found")
        return False

    print(f"\n{'=' * 60}\nProcessing: {excel_path.name}\n{'=' * 60}\n")

    try:
        # Read all sheets in a single pass over the file
        # dtype=object keeps cells as Excel stores them (text "001234" stays text)
        sheets = pd.read_excel(excel_path, sheet_name=None, dtype=object,
                               engine=excel_engine(excel_path))
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return False
    print(f"Found {len(sheets)} sheet(s): {', '.join(sheets)}\n")

    try:
        conn = psycopg2.connect(**conn_params)
    except Exception as e:
        print(f"Error connecting to PostgreSQL: {e}")
        return False
    print("✓ Connected to PostgreSQL\n")

    base_table_name = clean_name(excel_path.stem, 't_')
    try:
        with conn.cursor() as cursor:
            for sheet_name, df in sheets.items():
                if len(sheets) == 1:
                    table_name = base_table_name
                else:
                    table_name = f"{base_table_name}_{clean_name(sheet_name, 't_')}"
                print(f"Sheet '{sheet_name}' -> table {table_name}")
                load_sheet(cursor, table_name, df)
        conn.commit()
        print("✓ All changes committed successfully")
        return True
    except Exception as e:
        conn.rollback()
        print(f"\n✗ Error: {e}")
        print("All changes rolled back")
        return False
    finally:
        conn.close()


def main():
    if len(sys.argv) < 2:
        print("Usage: python excel_to_postgres.py <excel_file>")
        print("\nConnection settings come from the environment variables:")
        print("  PGHOST, PGPORT, PGDATABASE, PGUSER, PGPASSWORD")
        sys.exit(1)

    conn_params = {
        'host': os.getenv('PGHOST', 'localhost'),
        'port': os.getenv('PGPORT', '5432'),
        'database': os.getenv('PGDATABASE', 'your_database'),
        'user': os.getenv('PGUSER', 'your_user'),
        'password': os.getenv('PGPASSWORD', 'your_password'),
    }

    print("\nConnection parameters:")
    for key in ('host', 'port', 'database', 'user'):
        print(f"  {key.capitalize()}: {conn_params[key]}")

    sys.exit(0 if process_excel_file(sys.argv[1], conn_params) else 1)


if __name__ == '__main__':
    main()
