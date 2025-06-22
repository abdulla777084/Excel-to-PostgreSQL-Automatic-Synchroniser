import java.io.File;
import java.io.FileInputStream;
import java.sql.*;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.*;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import java.util.logging.*;
import java.time.*;

class ExcelProcessor {
    private static final Logger LOGGER = Logger.getLogger(ExcelProcessor.class.getName());

    public static int processFile(String filePath) {
        var row_count = 0;
        int skippedRows = 0;
        LOGGER.info("Starting processing of file: " + filePath);
        try (FileInputStream fis = new FileInputStream(new File(filePath))) {
            //read the file using Apache POI library
            Workbook workbook = filePath.endsWith(".xlsx") ? new XSSFWorkbook(fis) : new HSSFWorkbook(fis);
            //extract the sheets from the workbook
            Sheet metadataSheet = workbook.getSheet("metadata");
            Sheet mainDataSheet = workbook.getSheet("main_data");
            if (metadataSheet == null || mainDataSheet == null) {
                throw new IllegalArgumentException("Missing metadata or main_data sheet");
            }

            //The application reads the metadata sheet at runtime and dynamically builds a dynamic list of ColumnDefinition objects,
            //allowing support for any flat file structure without requiring code changes.
            List<ColumnDefinition> columnDefinitions = new ArrayList<>();
            for (int i = 1; i <= metadataSheet.getLastRowNum(); i++) {
                Row row = metadataSheet.getRow(i);
                if (row == null) continue;
                String rawName = row.getCell(0).getStringCellValue();
                //standardising column names from metadata sheet
                String name = rawName.trim().replaceAll("[^a-zA-Z0-9_]+", "_"); // a regular expression to filter out non-alphanumeric characters and replace with underscore
                String type = row.getCell(1).getStringCellValue();
                int length = row.getCell(2) != null ? (int) row.getCell(2).getNumericCellValue() : 255; //default to 255 if cell value is null
                int precision = row.getCell(3) != null ? (int) row.getCell(3).getNumericCellValue() : 0; //default to 0 if cell value is null
                int scale = row.getCell(4) != null ? (int) row.getCell(4).getNumericCellValue() : 0; //default to 0 if cell value is null
                boolean isMandatory = row.getCell(5) != null && row.getCell(5).getStringCellValue().equalsIgnoreCase("yes");
                boolean isKey = row.getCell(6) != null && row.getCell(6).getStringCellValue().equalsIgnoreCase("yes");

                columnDefinitions.add(new ColumnDefinition(name, type, length, precision, scale, isMandatory, isKey));
            }

            //"baseName" prepares a table name by removing .xls or .xlsx and replacing unnecessary characters from the filepath with underscores.
            String baseName = new File(filePath).getName().replaceFirst("\\.xlsx?$", "").replaceAll("[^a-zA-Z0-9_]+", "_");
            String stagingTable = baseName + "_staging";
            String finalTable = baseName + "_final";

            //create empty tables or updating them
            LOGGER.info("Creating or updating staging table: " + stagingTable);
            DatabaseManager.createOrUpdateTable(stagingTable, columnDefinitions, false);

            LOGGER.info("Creating or updating final table: " + finalTable);
            DatabaseManager.createOrUpdateTable(finalTable, columnDefinitions, true);

            // TRUNCATE STAGING TABLE BEFORE LOADING
            LOGGER.info("Truncating staging table: " + stagingTable);
            truncateTable(stagingTable);

            //transforming rows
            List<List<String>> mainData = new ArrayList<>();
            Set<String> keyValues = new HashSet<>(); // To track uniqueness of key fields
            for (int i = 1; i <= mainDataSheet.getLastRowNum(); i++) {
                Row row = mainDataSheet.getRow(i);

                if (row == null || isRowEmpty(row, columnDefinitions.size())) {
                    skippedRows++;
                    LOGGER.info("Skipping empty row at index: " + i);
                    continue; //Skipping empty rows = cleaning
                }
                List<String> rowData = new ArrayList<>();
                boolean isValid = true;
                StringBuilder keyCombo = new StringBuilder(); // For key uniqueness check
                for (int j = 0; j < columnDefinitions.size(); j++) {
                    Cell cell = row.getCell(j);
                    String value = cell != null ? cell.toString().trim() : ""; //formatting: trimming cell values
                    ColumnDefinition col = columnDefinitions.get(j);
                    // Validation checks
                    if (!validateField(value, col)) {
                        isValid = false;
                        LOGGER.warning("Validation failed for row " + i + ", column " + col.getName() + ": " + value);
                        break; //Skipping invalid rows = cleaning and validation
                    }
                    rowData.add(value);
                    if (col.isKey()) {
                        keyCombo.append(value).append("|");
                    }
                }
                // Check key uniqueness
                if (isValid && !keyCombo.toString().isEmpty()) {
                    if (!keyValues.add(keyCombo.toString())) {
                        isValid = false;
                        LOGGER.warning("Duplicate key found in row " + i + ": " + keyCombo);
                    }
                }
                if (isValid) {
                    mainData.add(rowData);
                } else {
                    LOGGER.warning("Skipping invalid row...");
                    skippedRows++;
                }
            }



            LOGGER.info("Inserting data into staging table");
            DatabaseManager.insertIntoStaging(stagingTable, columnDefinitions, mainData);

            LOGGER.info("Applying delta changes to final table");
            //DatabaseManager.applyDelta(stagingTable, finalTable, columnDefinitions);
             row_count= DatabaseManager.applyDelta(stagingTable, finalTable, columnDefinitions);
            LOGGER.info("Finished processing file: " + filePath);
        } catch (Exception e) {


            LOGGER.log(Level.SEVERE, "Error processing Excel file", e);
        }
        LOGGER.info("skipped rows "+skippedRows);
        //skipped rows are not transformed -> so total rows = transformed rows + skipped rows
        int totalRows = row_count + skippedRows;
        // Calculate the success rate before inserting into the final table (data accuracy)
        LOGGER.info("Transformation success rate: " + ((row_count * 100.0) / totalRows) + "%");

        double rejectionRate = (skippedRows * 100.0) / totalRows;
        LOGGER.info("Data rejection rate: " + rejectionRate + "%");

        return row_count;
    }

    //Validate field based on type, nullability (mandatory field check), and length (also updated class Column definition)
    //Row-level validation done automatically without manual handling
    private static boolean validateField(String value, ColumnDefinition col) {
    //Check nullability for mandatory fields / mandatory field check
        if (col.isMandatory() && (value == null || value.isEmpty())) {
            LOGGER.warning("Mandatory field " + col.getName() + " is null or empty");
            return false;
        }
        //Skip further validation if value is empty and not mandatory
        if (value == null || value.isEmpty()) {
            return true;
        }
        //Type checking
        try {
            switch (col.getType().toLowerCase()) {
                case "int":
                case "integer":
                    Double.parseDouble(value); //Check if it can be parsed as a number
                    break;
                case "decimal":
                    new java.math.BigDecimal(value); //Check decimal validity - decimal precision check
                    if (col.getPrecision() > 0 && value.replace(".", "").length() > col.getPrecision()) {
                        LOGGER.warning("Value " + value + " exceeds precision " + col.getPrecision() + " for " + col.getName());
                        return false;
                    }
                    break;
                case "date":
                    value = value.replace("Sept", "Sep");
                    try {
                        // date format validation
                        DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);
                        LocalDate.parse(value, formatter); //Check date format
                    } catch (DateTimeParseException e) {
                        LOGGER.warning("Invalid date format for " + col.getName() + ": " + value);
                        return false;
                    }
                    break;
                case "boolean":
                    if (!value.equalsIgnoreCase("true") && !value.equalsIgnoreCase("false")) {
                        LOGGER.warning("Invalid boolean value for " + col.getName() + ": " + value);
                        return false;
                    }
                    break;
                case "varchar":
                    //varchar length enforcement
                    if (col.getLength() > 0 && value.length() > col.getLength()) {
                        LOGGER.warning("Value " + value + " exceeds length " + col.getLength() + " for " + col.getName());
                        return false;
                    }
                    break;
                default:
                    LOGGER.warning("Unsupported type " + col.getType() + " for " + col.getName());
                    return false;
            }
        } catch (Exception e) {
            LOGGER.warning("Type validation failed for " + col.getName() + ": " + value);
            return false;
        }
        return true;
    }

    private static boolean isRowEmpty(Row row, int expectedSize) {
        for (int j = 0; j < expectedSize; j++) {
            Cell cell = row.getCell(j);
            if (cell != null && !cell.toString().trim().isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private static void truncateTable(String tableName) throws SQLException {
        try (Connection conn = DatabaseManager.getConnection();
             Statement stmt = conn.createStatement()) {
            String sql = "TRUNCATE TABLE " + tableName;
            stmt.executeUpdate(sql);
            LOGGER.info("Successfully truncated table: " + tableName);
        } catch (SQLException e) {
            LOGGER.log(Level.SEVERE, "Error truncating table: " + tableName, e);
            throw e; //Re-throw the exception to be caught in processFile
        }
    }
}