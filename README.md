# Excel to PostgreSQL Table Creator

Two implementations to convert Excel files to PostgreSQL tables automatically.

### Preparacion de archivos excel
- El nombre del excel es el nombre de la tabla
- Tener en cuenta los nombres de las columnas en el excel porque son las que se usan luego en las queries
- Revisar bien el tipo de datos

## Features

- ✅ Reads `.xls`, `.xlsx`, and `.xlsm` files
- ✅ Creates one table per sheet (with sheet name suffix if multiple sheets)
- ✅ Example: file_name.xls with one sheet will generate a table file_terceros
- ✅ If file_name.xls contains two or more sheets (sheet1,sheet2, etc) it will generate tables: file_terceros_sheet1 file_terceros_sheet2, etc
- ✅ Uses first row as column names
- ✅ Automatically infers PostgreSQL data types (INTEGER, DOUBLE PRECISION, TEXT, TIMESTAMP, BOOLEAN)
- ✅ Handles NULL values properly
- ✅ Cleans table and column names to be PostgreSQL compliant
- ✅ Handles duplicate column names
- ✅ Loads data with `COPY ... FROM STDIN` (much faster than INSERTs)
- ✅ (Python) All columns are created as TEXT; values are stored as shown in Excel (codes keep leading zeros, empty cells become NULL)
- ✅ Transaction support (commits all or rolls back on error)

## Python Version

### Requirements

### Activate Environment
```bash
python3 -m venv venv
source venv/bin/activate
```

### Run script
```bash
./run_import.sh file.xls
```

```bash
pip install pandas openpyxl xlrd psycopg2-binary python-calamine
# python-calamine is optional but reads Excel files ~4x faster
```

### Usage

```bash
# Set connection via environment variables
export PGHOST=localhost
export PGPORT=5432
export PGDATABASE=mydb
export PGUSER=myuser
export PGPASSWORD=mypassword

# Run the script
python excel_to_postgres.py sales_data.xlsx
```

Or modify the connection parameters directly in the script (lines 179-184).

### Example Output

```
Connection parameters:
  Host: localhost
  Port: 5432
  Database: inventory
  User: postgres

============================================================
Processing: sales_data.xlsx
============================================================

Found 2 sheet(s): Sales, Returns

✓ Connected to PostgreSQL

Processing sheet: Sales
  Creating table: sales_data_sales
  Columns: date, product, quantity, price, total
  Inserting 1523 rows...
  ✓ Table sales_data_sales created successfully with 1523 rows

Processing sheet: Returns
  Creating table: sales_data_returns
  Columns: date, product, reason, quantity
  Inserting 87 rows...
  ✓ Table sales_data_returns created successfully with 87 rows

✓ All changes committed successfully
```

## Java Version

### Requirements

Add these dependencies to your project. Here's the Maven `pom.xml`:

```xml
<dependencies>
    <!-- Apache POI for Excel reading -->
    <dependency>
        <groupId>org.apache.poi</groupId>
        <artifactId>poi</artifactId>
        <version>5.2.3</version>
    </dependency>
    <dependency>
        <groupId>org.apache.poi</groupId>
        <artifactId>poi-ooxml</artifactId>
        <version>5.2.3</version>
    </dependency>
    
    <!-- PostgreSQL JDBC Driver -->
    <dependency>
        <groupId>org.postgresql</groupId>
        <artifactId>postgresql</artifactId>
        <version>42.6.0</version>
    </dependency>
</dependencies>
```

Or download JARs manually:
- Apache POI: https://poi.apache.org/download.html
- PostgreSQL JDBC: https://jdbc.postgresql.org/download/

### Compilation

With dependencies in `lib/` folder:

```bash
javac -cp ".:lib/*" ExcelToPostgres.java
```

### Usage

```bash
# Set connection via environment variables
export PGHOST=localhost
export PGPORT=5432
export PGDATABASE=mydb
export PGUSER=myuser
export PGPASSWORD=mypassword

# Run
java -cp ".:lib/*" ExcelToPostgres sales_data.xlsx
```

Or modify connection parameters in the code (lines 210-214).

## How It Works

### 1. Table Naming

- **Single sheet**: Table name = filename (cleaned)
  - `sales_data.xlsx` → `sales_data`
  
- **Multiple sheets**: Table name = filename_sheetname (cleaned)
  - `sales_data.xlsx` with sheets "Sales" and "Returns"
  - → `sales_data_sales` and `sales_data_returns`

### 2. Name Cleaning

- Converts to lowercase
- Replaces spaces and special characters with underscores
- Removes consecutive underscores
- Ensures doesn't start with a number (adds prefix if needed)
- Example: `Product Name (USD)` → `product_name_usd`

### 3. Type Inference

The tool samples the data to determine the best PostgreSQL type:

| Excel Data | PostgreSQL Type |
|------------|-----------------|
| Whole numbers | INTEGER or BIGINT |
| Decimals | DOUBLE PRECISION |
| Dates | TIMESTAMP |
| TRUE/FALSE | BOOLEAN |
| Text/Mixed | TEXT |

### 4. Data Import Process

1. Reads Excel file and identifies all sheets
2. For each sheet:
   - Reads first row as column headers
   - Infers data types by sampling column data
   - Creates cleaned table name
   - Drops existing table (if exists)
   - Creates new table with inferred schema
   - Inserts data in batches (1000 rows per batch)
3. Commits all changes as a single transaction
4. Rolls back everything if any error occurs

## Important Notes

### ⚠️ DROP TABLE Behavior

**Both versions will DROP existing tables with the same name!** 

If you want to preserve existing data, you have two options:

1. **Modify the code** to skip the DROP statement
2. **Use different filenames** or manually rename tables after import

### Handling Edge Cases

- **Empty sheets**: Skipped with a warning
- **Duplicate column names**: Automatically suffixed with `_1`, `_2`, etc.
- **Empty column headers**: Named as `unnamed_col` with suffixes
- **NULL values**: Properly handled as PostgreSQL NULL
- **Formulas**: Evaluated and their results are stored (not the formula itself)

### Performance

- **Batch inserts**: 1000 rows per batch for optimal performance
- **Large files**: Both versions handle large files efficiently
  - Python uses pandas chunking
  - Java streams data row-by-row

## Customization Options

### Change Batch Size

**Python** (line 96):
```python
batch_size = 1000  # Change this value
```

**Java** (line 245):
```java
if (insertedRows % 1000 == 0) {  // Change 1000
```

### Disable DROP TABLE

**Python** (line 74):
```python
# Comment out these lines:
# drop_query = sql.SQL("DROP TABLE IF EXISTS {}").format(
#     sql.Identifier(table_name)
# )
# cursor.execute(drop_query)
```

**Java** (line 186):
```java
// Comment out:
// stmt.execute("DROP TABLE IF EXISTS " + tableName);
```

### Modify Type Inference

Both versions have functions for type inference that you can customize:
- **Python**: `infer_postgres_type()` (line 45)
- **Java**: `inferPostgresType()` (line 89)

For example, to use VARCHAR instead of TEXT:

```python
# Python
def infer_postgres_type(dtype, series):
    # ... existing code ...
    else:
        # Check max length
        max_len = series.astype(str).str.len().max()
        if pd.isna(max_len) or max_len > 255:
            return 'TEXT'
        return f'VARCHAR({int(max_len) + 10})'
```

## Troubleshooting

### Python Issues

**ImportError: No module named 'pandas'**
```bash
pip install pandas openpyxl psycopg2-binary --break-system-packages
```

**SSL/Connection errors**
```bash
# Add to connection parameters:
'sslmode': 'require'  # or 'disable' for local dev
```

### Java Issues

**ClassNotFoundException: org.postgresql.Driver**
- Make sure postgresql JDBC jar is in classpath

**NoClassDefFoundError: org/apache/poi/...**
- Make sure all POI jars are in classpath (poi, poi-ooxml, poi-ooxml-schemas, xmlbeans, commons-compress, commons-collections4)

**OutOfMemoryError**
- Increase heap: `java -Xmx2G -cp ...`

## Example Files

### Test with sample data:

**test_data.xlsx** with sheet "Products":
```
Product ID | Name           | Price | Stock
1         | Widget A       | 19.99 | 150
2         | Gadget B       | 29.99 | 75
3         | Tool C         | 49.99 | 200
```

Will create table `test_data_products`:
```sql
CREATE TABLE test_data_products (
    product_id INTEGER,
    name TEXT,
    price DOUBLE PRECISION,
    stock INTEGER
);
```

## License

Free to use and modify for your needs.
# importarExcelAPostgresql
