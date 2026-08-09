#!/usr/bin/env python3
"""
Excel to PostgreSQL Table Creator
Reads Excel files and creates PostgreSQL tables based on sheet structure
"""

import pandas as pd
import psycopg2
from psycopg2 import sql
import sys
import os
from pathlib import Path


def clean_table_name(name):
    """
    Clean table name to be PostgreSQL compliant
    - Convert to lowercase
    - Replace spaces and special chars with underscores
    - Remove consecutive underscores
    """
    # Replace non-alphanumeric with underscore
    clean = ''.join(c if c.isalnum() else '_' for c in name)
    # Remove consecutive underscores
    while '__' in clean:
        clean = clean.replace('__', '_')
    # Remove leading/trailing underscores
    clean = clean.strip('_').lower()
    # Ensure it doesn't start with a number
    if clean and clean[0].isdigit():
        clean = 't_' + clean
    return clean


def clean_column_name(name):
    """Clean column names to be PostgreSQL compliant"""
    # Convert to string in case it's not
    name = str(name)
    # Same logic as table names
    clean = ''.join(c if c.isalnum() else '_' for c in name)
    while '__' in clean:
        clean = clean.replace('__', '_')
    clean = clean.strip('_').lower()
    if clean and clean[0].isdigit():
        clean = 'col_' + clean
    # Handle empty column names
    if not clean:
        clean = 'unnamed_col'
    return clean


def infer_postgres_type(dtype, series):
    """
    Infer PostgreSQL data type from pandas dtype and actual data
    """
    # Check for numeric types
    if pd.api.types.is_integer_dtype(dtype):
        max_val = series.max()
        min_val = series.min()
        if pd.isna(max_val):
            return 'INTEGER'
        if min_val >= -2147483648 and max_val <= 2147483647:
            return 'INTEGER'
        else:
            return 'BIGINT'
    
    elif pd.api.types.is_float_dtype(dtype):
        return 'DOUBLE PRECISION'
    
    elif pd.api.types.is_bool_dtype(dtype):
        return 'BOOLEAN'
    
    elif pd.api.types.is_datetime64_any_dtype(dtype):
        return 'TIMESTAMP'
    
    # Default to TEXT for everything else
    # You could add VARCHAR(n) logic here if you want to check max length
    else:
        return 'TEXT'


def create_table_from_dataframe(cursor, table_name, df):
    """
    Create a PostgreSQL table from a pandas DataFrame
    Returns True if successful, False otherwise
    """
    if df.empty:
        print(f"  ⚠ Sheet is empty, skipping table creation")
        return False
    
    # Clean column names
    clean_columns = [clean_column_name(col) for col in df.columns]
    
    # Check for duplicate column names
    if len(clean_columns) != len(set(clean_columns)):
        print(f"  ⚠ Warning: Duplicate column names detected, adding suffixes")
        seen = {}
        for i, col in enumerate(clean_columns):
            if col in seen:
                seen[col] += 1
                clean_columns[i] = f"{col}_{seen[col]}"
            else:
                seen[col] = 0
    
    # Build column definitions with inferred types
    column_defs = []
    for original_col, clean_col in zip(df.columns, clean_columns):
        pg_type = infer_postgres_type(df[original_col].dtype, df[original_col])
        column_defs.append(f"{clean_col} {pg_type}")
    
    # Drop table if exists (you might want to make this optional)
    drop_query = sql.SQL("DROP TABLE IF EXISTS {}").format(
        sql.Identifier(table_name)
    )
    cursor.execute(drop_query)
    
    # Create table
    create_query = sql.SQL("CREATE TABLE {} ({})").format(
        sql.Identifier(table_name),
        sql.SQL(', '.join(column_defs))
    )
    
    print(f"  Creating table: {table_name}")
    print(f"  Columns: {', '.join(clean_columns)}")
    cursor.execute(create_query)
    
    # Insert data
    print(f"  Inserting {len(df)} rows...")
    
    # Replace NaN with None for proper NULL insertion
    df_clean = df.copy()
    df_clean.columns = clean_columns
    df_clean = df_clean.where(pd.notna(df_clean), None)
    
    # Build insert query
    insert_query = sql.SQL("INSERT INTO {} ({}) VALUES ({})").format(
        sql.Identifier(table_name),
        sql.SQL(', ').join(map(sql.Identifier, clean_columns)),
        sql.SQL(', ').join(sql.Placeholder() * len(clean_columns))
    )
    
    # Insert rows in batches
    batch_size = 1000
    for i in range(0, len(df_clean), batch_size):
        batch = df_clean.iloc[i:i+batch_size]
        cursor.executemany(insert_query, batch.values.tolist())
    
    print(f"  ✓ Table {table_name} created successfully with {len(df)} rows\n")
    return True


def process_excel_file(excel_path, conn_params):
    """
    Process an Excel file and create PostgreSQL tables
    """
    excel_path = Path(excel_path)
    
    if not excel_path.exists():
        print(f"Error: File '{excel_path}' not found")
        return False
    
    print(f"\n{'='*60}")
    print(f"Processing: {excel_path.name}")
    print(f"{'='*60}\n")
    
    # Read all sheets
    try:
        excel_file = pd.ExcelFile(excel_path)
        sheet_names = excel_file.sheet_names
        print(f"Found {len(sheet_names)} sheet(s): {', '.join(sheet_names)}\n")
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return False
    
    # Connect to PostgreSQL
    try:
        conn = psycopg2.connect(**conn_params)
        conn.autocommit = False
        cursor = conn.cursor()
        print("✓ Connected to PostgreSQL\n")
    except Exception as e:
        print(f"Error connecting to PostgreSQL: {e}")
        return False
    
    # Base table name from filename
    base_table_name = clean_table_name(excel_path.stem)
    
    try:
        for i, sheet_name in enumerate(sheet_names):
            print(f"Processing sheet: {sheet_name}")
            
            # Read sheet
            df = pd.read_excel(excel_path, sheet_name=sheet_name)
            
            # Generate table name
            if len(sheet_names) == 1:
                table_name = base_table_name
            else:
                clean_sheet = clean_table_name(sheet_name)
                table_name = f"{base_table_name}_{clean_sheet}"
            
            # Create table and insert data
            create_table_from_dataframe(cursor, table_name, df)
        
        # Commit all changes
        conn.commit()
        print("✓ All changes committed successfully")
        return True
        
    except Exception as e:
        conn.rollback()
        print(f"\n✗ Error: {e}")
        print("All changes rolled back")
        return False
    
    finally:
        cursor.close()
        conn.close()


def main():
    """Main function with connection parameters"""
    
    if len(sys.argv) < 2:
        print("Usage: python excel_to_postgres.py <excel_file>")
        print("\nYou can also set these environment variables:")
        print("  PGHOST, PGPORT, PGDATABASE, PGUSER, PGPASSWORD")
        sys.exit(1)
    
    excel_file = sys.argv[1]
    
    # Connection parameters - modify these or use environment variables
    conn_params = {
        'host': os.getenv('PGHOST', 'localhost'),
        'port': os.getenv('PGPORT', '5432'),
        'database': os.getenv('PGDATABASE', 'your_database'),
        'user': os.getenv('PGUSER', 'your_user'),
        'password': os.getenv('PGPASSWORD', 'your_password')
    }
    
    print("\nConnection parameters:")
    print(f"  Host: {conn_params['host']}")
    print(f"  Port: {conn_params['port']}")
    print(f"  Database: {conn_params['database']}")
    print(f"  User: {conn_params['user']}")
    
    success = process_excel_file(excel_file, conn_params)
    sys.exit(0 if success else 1)


if __name__ == '__main__':
    main()
