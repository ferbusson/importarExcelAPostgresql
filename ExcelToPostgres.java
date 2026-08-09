import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.sql.*;
import java.util.*;

/**
 * Excel to PostgreSQL Table Creator
 * Reads Excel files and creates PostgreSQL tables based on sheet structure
 */
public class ExcelToPostgres {

    private Connection conn;
    
    public ExcelToPostgres(String host, String port, String database, String user, String password) 
            throws SQLException {
        String url = String.format("jdbc:postgresql://%s:%s/%s", host, port, database);
        this.conn = DriverManager.getConnection(url, user, password);
        this.conn.setAutoCommit(false);
    }
    
    /**
     * Clean table/column names to be PostgreSQL compliant
     */
    private String cleanName(String name, boolean isColumn) {
        if (name == null || name.trim().isEmpty()) {
            return isColumn ? "unnamed_col" : "unnamed_table";
        }
        
        // Replace non-alphanumeric with underscore
        String clean = name.replaceAll("[^a-zA-Z0-9]", "_");
        
        // Remove consecutive underscores
        while (clean.contains("__")) {
            clean = clean.replace("__", "_");
        }
        
        // Remove leading/trailing underscores
        clean = clean.replaceAll("^_+|_+$", "").toLowerCase();
        
        // Ensure doesn't start with number
        if (!clean.isEmpty() && Character.isDigit(clean.charAt(0))) {
            clean = (isColumn ? "col_" : "t_") + clean;
        }
        
        return clean;
    }
    
    /**
     * Infer PostgreSQL data type from Excel cell types in a column
     */
    private String inferPostgresType(Sheet sheet, int columnIndex) {
        int numericCount = 0;
        int dateCount = 0;
        int booleanCount = 0;
        int totalNonEmpty = 0;
        boolean hasDecimals = false;
        
        // Sample first 100 rows (or all if less)
        int rowsToCheck = Math.min(sheet.getLastRowNum(), 100);
        
        for (int i = 1; i <= rowsToCheck; i++) { // Start from 1 to skip header
            Row row = sheet.getRow(i);
            if (row == null) continue;
            
            Cell cell = row.getCell(columnIndex);
            if (cell == null || cell.getCellType() == CellType.BLANK) continue;
            
            totalNonEmpty++;
            
            switch (cell.getCellType()) {
                case NUMERIC:
                    if (DateUtil.isCellDateFormatted(cell)) {
                        dateCount++;
                    } else {
                        numericCount++;
                        double value = cell.getNumericCellValue();
                        if (value != Math.floor(value)) {
                            hasDecimals = true;
                        }
                    }
                    break;
                case BOOLEAN:
                    booleanCount++;
                    break;
            }
        }
        
        if (totalNonEmpty == 0) {
            return "TEXT";
        }
        
        // Determine type based on majority
        if (dateCount > totalNonEmpty * 0.8) {
            return "TIMESTAMP";
        } else if (booleanCount > totalNonEmpty * 0.8) {
            return "BOOLEAN";
        } else if (numericCount > totalNonEmpty * 0.8) {
            return hasDecimals ? "DOUBLE PRECISION" : "INTEGER";
        }
        
        return "TEXT";
    }
    
    /**
     * Extract cell value as appropriate type
     */
    private Object getCellValue(Cell cell) {
        if (cell == null) {
            return null;
        }
        
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return new Timestamp(cell.getDateCellValue().getTime());
                } else {
                    double value = cell.getNumericCellValue();
                    // Return as integer if it's a whole number
                    if (value == Math.floor(value)) {
                        return (long) value;
                    }
                    return value;
                }
            case BOOLEAN:
                return cell.getBooleanCellValue();
            case FORMULA:
                // Evaluate formula
                FormulaEvaluator evaluator = cell.getSheet().getWorkbook()
                        .getCreationHelper().createFormulaEvaluator();
                CellValue cellValue = evaluator.evaluate(cell);
                switch (cellValue.getCellType()) {
                    case NUMERIC:
                        return cellValue.getNumberValue();
                    case STRING:
                        return cellValue.getStringValue();
                    case BOOLEAN:
                        return cellValue.getBooleanValue();
                    default:
                        return null;
                }
            case BLANK:
            default:
                return null;
        }
    }
    
    /**
     * Create table from sheet
     */
    private void createTableFromSheet(Sheet sheet, String tableName) throws SQLException {
        System.out.println("Processing sheet: " + sheet.getSheetName());
        
        Row headerRow = sheet.getRow(0);
        if (headerRow == null) {
            System.out.println("  ⚠ Sheet is empty, skipping");
            return;
        }
        
        // Extract and clean column names
        List<String> columnNames = new ArrayList<>();
        List<String> columnTypes = new ArrayList<>();
        int columnCount = headerRow.getLastCellNum();
        
        for (int i = 0; i < columnCount; i++) {
            Cell cell = headerRow.getCell(i);
            String colName = cell != null ? cell.toString() : "column_" + i;
            String cleanName = cleanName(colName, true);
            
            // Handle duplicate column names
            String finalName = cleanName;
            int suffix = 1;
            while (columnNames.contains(finalName)) {
                finalName = cleanName + "_" + suffix++;
            }
            
            columnNames.add(finalName);
            columnTypes.add(inferPostgresType(sheet, i));
        }
        
        System.out.println("  Creating table: " + tableName);
        System.out.println("  Columns: " + String.join(", ", columnNames));
        
        // Drop table if exists
        try (Statement stmt = conn.createStatement()) {
            stmt.execute("DROP TABLE IF EXISTS " + tableName);
        }
        
        // Build CREATE TABLE statement
        StringBuilder createSQL = new StringBuilder("CREATE TABLE ");
        createSQL.append(tableName).append(" (");
        for (int i = 0; i < columnNames.size(); i++) {
            if (i > 0) createSQL.append(", ");
            createSQL.append(columnNames.get(i)).append(" ").append(columnTypes.get(i));
        }
        createSQL.append(")");
        
        try (Statement stmt = conn.createStatement()) {
            stmt.execute(createSQL.toString());
        }
        
        // Insert data
        int rowCount = sheet.getLastRowNum();
        System.out.println("  Inserting " + rowCount + " rows...");
        
        // Build INSERT statement
        StringBuilder insertSQL = new StringBuilder("INSERT INTO ");
        insertSQL.append(tableName).append(" (");
        insertSQL.append(String.join(", ", columnNames));
        insertSQL.append(") VALUES (");
        for (int i = 0; i < columnNames.size(); i++) {
            if (i > 0) insertSQL.append(", ");
            insertSQL.append("?");
        }
        insertSQL.append(")");
        
        try (PreparedStatement pstmt = conn.prepareStatement(insertSQL.toString())) {
            int insertedRows = 0;
            
            for (int rowNum = 1; rowNum <= rowCount; rowNum++) {
                Row row = sheet.getRow(rowNum);
                if (row == null) continue;
                
                for (int colNum = 0; colNum < columnNames.size(); colNum++) {
                    Cell cell = row.getCell(colNum);
                    Object value = getCellValue(cell);
                    pstmt.setObject(colNum + 1, value);
                }
                
                pstmt.addBatch();
                insertedRows++;
                
                // Execute batch every 1000 rows
                if (insertedRows % 1000 == 0) {
                    pstmt.executeBatch();
                }
            }
            
            // Execute remaining batch
            pstmt.executeBatch();
            System.out.println("  ✓ Table " + tableName + " created with " + insertedRows + " rows\n");
        }
    }
    
    /**
     * Process Excel file
     */
    public void processExcelFile(String filePath) throws Exception {
        File file = new File(filePath);
        if (!file.exists()) {
            throw new IllegalArgumentException("File not found: " + filePath);
        }
        
        System.out.println("\n" + "=".repeat(60));
        System.out.println("Processing: " + file.getName());
        System.out.println("=".repeat(60) + "\n");
        
        Workbook workbook;
        try (FileInputStream fis = new FileInputStream(file)) {
            // Determine workbook type based on extension
            String fileName = file.getName().toLowerCase();
            if (fileName.endsWith(".xlsx") || fileName.endsWith(".xlsm")) {
                workbook = new XSSFWorkbook(fis);
            } else if (fileName.endsWith(".xls")) {
                workbook = new HSSFWorkbook(fis);
            } else {
                throw new IllegalArgumentException("Unsupported file format. Use .xls, .xlsx, or .xlsm");
            }
        }
        
        int sheetCount = workbook.getNumberOfSheets();
        System.out.println("Found " + sheetCount + " sheet(s)\n");
        
        // Base table name from filename
        String baseTableName = cleanName(
            file.getName().replaceAll("\\.(xlsx|xlsm|xls)$", ""), 
            false
        );
        
        try {
            for (int i = 0; i < sheetCount; i++) {
                Sheet sheet = workbook.getSheetAt(i);
                
                // Generate table name
                String tableName;
                if (sheetCount == 1) {
                    tableName = baseTableName;
                } else {
                    String cleanSheetName = cleanName(sheet.getSheetName(), false);
                    tableName = baseTableName + "_" + cleanSheetName;
                }
                
                createTableFromSheet(sheet, tableName);
            }
            
            conn.commit();
            System.out.println("✓ All changes committed successfully");
            
        } catch (Exception e) {
            conn.rollback();
            System.err.println("\n✗ Error: " + e.getMessage());
            System.err.println("All changes rolled back");
            throw e;
        } finally {
            workbook.close();
        }
    }
    
    public void close() throws SQLException {
        if (conn != null && !conn.isClosed()) {
            conn.close();
        }
    }
    
    public static void main(String[] args) {
        if (args.length < 1) {
            System.err.println("Usage: java ExcelToPostgres <excel_file>");
            System.err.println("\nYou can set these environment variables:");
            System.err.println("  PGHOST, PGPORT, PGDATABASE, PGUSER, PGPASSWORD");
            System.exit(1);
        }
        
        String excelFile = args[0];
        
        // Connection parameters from environment or defaults
        String host = System.getenv().getOrDefault("PGHOST", "localhost");
        String port = System.getenv().getOrDefault("PGPORT", "5432");
        String database = System.getenv().getOrDefault("PGDATABASE", "your_database");
        String user = System.getenv().getOrDefault("PGUSER", "your_user");
        String password = System.getenv().getOrDefault("PGPASSWORD", "your_password");
        
        System.out.println("\nConnection parameters:");
        System.out.println("  Host: " + host);
        System.out.println("  Port: " + port);
        System.out.println("  Database: " + database);
        System.out.println("  User: " + user);
        
        ExcelToPostgres converter = null;
        try {
            converter = new ExcelToPostgres(host, port, database, user, password);
            System.out.println("✓ Connected to PostgreSQL\n");
            
            converter.processExcelFile(excelFile);
            
        } catch (Exception e) {
            System.err.println("Error: " + e.getMessage());
            e.printStackTrace();
            System.exit(1);
        } finally {
            if (converter != null) {
                try {
                    converter.close();
                } catch (SQLException e) {
                    e.printStackTrace();
                }
            }
        }
    }
}
