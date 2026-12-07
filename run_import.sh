#!/bin/bash
#
# Quick setup and run script for Excel to PostgreSQL converter (Python version)
#

set -e

echo "Excel to PostgreSQL Converter - Setup & Run"
echo "==========================================="
echo ""

# Check if Python is installed
if ! command -v python3 &> /dev/null; then
    echo "Error: Python 3 is not installed"
    exit 1
fi

echo "✓ Python 3 found: $(python3 --version)"

# Check if pip is available
if ! command -v pip3 &> /dev/null; then
    echo "Error: pip3 is not installed"
    exit 1
fi

echo "✓ pip3 found"
echo ""

# Install dependencies if needed
echo "Checking dependencies..."
pip3 show pandas &> /dev/null || NEED_PANDAS=1
pip3 show openpyxl &> /dev/null || NEED_OPENPYXL=1
pip3 show xlrd &> /dev/null || NEED_XLRD=1
pip3 show python-calamine &> /dev/null || NEED_CALAMINE=1
pip3 show psycopg2 &> /dev/null || pip3 show psycopg2-binary &> /dev/null || NEED_PSYCOPG2=1

if [ ! -z "$NEED_PANDAS" ] || [ ! -z "$NEED_OPENPYXL" ] || [ ! -z "$NEED_PSYCOPG2" ] || [ ! -z "$NEED_XLRD" ] || [ ! -z "$NEED_CALAMINE" ]; then
    echo ""
    echo "Missing dependencies detected. Installing..."
    pip install pandas openpyxl psycopg2-binary xlrd python-calamine
    echo ""
    echo "✓ Dependencies installed"
else
    echo "✓ All dependencies already installed"
fi

echo ""
echo "==========================================="
echo ""

# Check for environment variables
if [ -z "$PGHOST" ]; then
    echo "⚠ Warning: PGHOST not set, using default 'localhost'"
    read -p "Enter hosts: " PGHOST
    export PGHOST
fi

if [ -z "$PGPORT" ]; then
    echo "⚠ Warning: PGPORT not set, using default '5432'"
    read -p "Enter port: " PGPORT
    export PGPORT
fi

if [ -z "$PGDATABASE" ]; then
    echo "⚠ Warning: PGDATABASE not set"
    read -p "Enter database name: " PGDATABASE
    export PGDATABASE
fi

if [ -z "$PGUSER" ]; then
    echo "⚠ Warning: PGUSER not set"
    read -p "Enter username: " PGUSER
    export PGUSER
fi

if [ -z "$PGPASSWORD" ]; then
    echo "⚠ Warning: PGPASSWORD not set"
    read -sp "Enter password: " PGPASSWORD
    echo ""
    export PGPASSWORD
fi

echo ""
echo "Connection settings:"
echo "  Host: $PGHOST"
echo "  Port: $PGPORT"
echo "  Database: $PGDATABASE"
echo "  User: $PGUSER"
echo ""

# Check if file argument provided
if [ -z "$1" ]; then
    echo "Error: No Excel file specified"
    echo ""
    echo "Usage: $0 <excel_file.xlsx>"
    echo ""
    echo "Example: $0 sales_data.xlsx"
    exit 1
fi

EXCEL_FILE="$1"

if [ ! -f "$EXCEL_FILE" ]; then
    echo "Error: File not found: $EXCEL_FILE"
    exit 1
fi

echo "Processing file: $EXCEL_FILE"
echo ""

# Run the Python script
python3 excel_to_postgres.py "$EXCEL_FILE"

EXIT_CODE=$?

if [ $EXIT_CODE -eq 0 ]; then
    echo ""
    echo "========================================="
    echo "✓ Import completed successfully!"
    echo "========================================="
else
    echo ""
    echo "========================================="
    echo "✗ Import failed with exit code: $EXIT_CODE"
    echo "========================================="
fi

exit $EXIT_CODE
