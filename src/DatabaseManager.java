import java.security.MessageDigest;
import java.sql.*;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.*;
import java.util.Date;
import java.util.stream.Collectors;
import java.util.logging.*;

public class DatabaseManager {
    private static final Logger LOGGER = Logger.getLogger(DatabaseManager.class.getName());
    private static final String URL = "jdbc:postgresql://localhost:5432/excel";
    private static final String USER = "your-username";
    private static final String PASSWORD = "your-password"; // Replace with your actual PostgresSQL password
    public static Connection getConnection() throws SQLException {
        try {
            Class.forName("org.postgresql.Driver");
        } catch (ClassNotFoundException e) {
            throw new SQLException("PostgreSQL JDBC Driver not found.", e);
        }
        return DriverManager.getConnection(URL, USER, PASSWORD);
    }

    //Create or update staging table (not update data)  and final table in PostgreSQL if it doesn't already exist
    //The application reads what the column names, types and constraints will be from the Excel metadata sheet,
    //and builds the SQL CREATE TABLE statement dynamically based on that Excel metadata.
    public static void createOrUpdateTable(String tableName, List<ColumnDefinition> columns, boolean isFinal) throws SQLException {
        // Opens a database connection and creates a SQL statement object
        try (Connection conn = getConnection(); Statement stmt = conn.createStatement()) {
            // Gets database metadata to check existing tables
            DatabaseMetaData dbMeta = conn.getMetaData(); //object provided by the database connection through JDBC driver that gives information about the database itself
            // Search if a table with the given name already exists ( + PostgreSQL stores names lowercase by default)
            ResultSet tables = dbMeta.getTables(null, null, tableName.toLowerCase(), null);
            //Check if table exists
            boolean tableExists = tables.next();

            if (!tableExists) {

                StringBuilder sb = new StringBuilder();
                //Adds create table statement with the table name
                sb.append("CREATE TABLE ").append("\"").append(tableName.toLowerCase()).append("\"").append(" (");
                //Loops through all columns defined in metadata to add their names and types
                for (int i = 0; i < columns.size(); i++) {
                    ColumnDefinition col = columns.get(i);
                    sb.append("\"").append(col.getName().toLowerCase()).append("\"").append(" ");
                    sb.append(getSQLType(col)).append(", ");
                }

                //This is for adding row_hash column to both tables to store the computed hash for each row
                sb.append("row_hash VARCHAR(64), ");
                //also adds a 'last_updated' timestamp column
                if (isFinal) {
                    sb.append("last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP, ");
                }
                //Removes the last comma and space to satisfy sql syntax rules
                sb.setLength(sb.length() - 2);
                sb.append(")"); //finish building the SQL statement
                stmt.executeUpdate(sb.toString());
            }
        }
    }
    //get SQL type from metadata for each column and return translated real SQL types
    private static String getSQLType(ColumnDefinition col) {
        switch (col.getType().toLowerCase()) {
            case "varchar":
                int len = col.getLength() > 0 ? col.getLength() : 255;
                return "VARCHAR(" + len + ")";
            case "decimal":
                int precision = col.getPrecision() > 0 ? col.getPrecision() : 10;
                //scale is not validated but enforced by the database
                int scale = col.getScale(); //'scale' has private access in 'ColumnDefinition' ".scale" -> "getScale()"
                return "NUMERIC(" + precision + "," + scale + ")";
            case "int":
            case "integer":
                return "INTEGER";
            case "date":
                return "DATE";
            case "boolean":
                return "BOOLEAN";
            default:
                return "VARCHAR(255)";
        }
    }

    //dynamically builds and executes insert statements (INSERT INTO staging table) for each row into the staging table
    public static void insertIntoStaging(String tableName, List<ColumnDefinition> columns, List<List<String>> data) throws SQLException {
        try (Connection conn = getConnection()) {
            StringBuilder sql = new StringBuilder("INSERT INTO \"").append(tableName.toLowerCase()).append("\" (");

            for (ColumnDefinition col : columns) {
                sql.append("\"").append(col.getName().toLowerCase()).append("\", ");
            }
            sql.append("row_hash) VALUES (");
            for (int i = 0; i < columns.size(); i++) {
                sql.append("?");
                if (i < columns.size() - 1) {
                    sql.append(", ");
                }
            }
            sql.append(", ?)");

            //Prepare → Convert → Hash → Batch → Insert
            //Prepares an SQL INSERT statement for the staging table and fills it with the row values,
            //converting each value to the correct database type, and batches the insert statements
            //to make the database interaction faster and more efficient.
            try (PreparedStatement stmt = conn.prepareStatement(sql.toString())) { //Prepares the SQL
                for (List<String> row : data) {
                    StringBuilder hashBuilder = new StringBuilder();
                    for (int i = 0; i < row.size(); i++) { //For every row from the Excel main_data sheet
                        String val = row.get(i); //VAL IS A CELL VALUE
                        ColumnDefinition currentColumn = columns.get(i);
                        //Check what type the column should be (int, decimal, date, boolean, varchar).
                        //Convert the value to the correct SQL type to match the expected SQL data type based on the metadata.
                        //If the value is empty, insert NULL in the database instead.
                        try {
                            switch (currentColumn.getType().toLowerCase()) {
                                case "int":
                                case "integer":
                                    if (!val.isEmpty()) {
                                        stmt.setInt(i + 1, (int) Double.parseDouble(val));
                                    } else {
                                        stmt.setNull(i + 1, Types.INTEGER);
                                    }
                                    break;
                                case "decimal":
                                    if (!val.isEmpty()) {
                                        stmt.setBigDecimal(i + 1, new java.math.BigDecimal(val));
                                    } else {
                                        stmt.setNull(i + 1, Types.NUMERIC);
                                    }
                                    break;
                                case "date":
                                    if (!val.isEmpty()) {
                                        try {
                                            // Try parsing as a numeric Excel date first
                                            Date javaDate = org.apache.poi.ss.usermodel.DateUtil.getJavaDate(Double.parseDouble(val));
                                            stmt.setDate(i + 1, new java.sql.Date(javaDate.getTime()));
                                        } catch (NumberFormatException nfe) {
                                            // If not a numeric date, try parsing as a string
                                            DateTimeFormatter formatter = DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH);
                                            try {
                                                val = val.replace("Sept", "Sep");
                                                LocalDate localDate = LocalDate.parse(val, formatter);
                                                stmt.setDate(i + 1, java.sql.Date.valueOf(localDate));
                                            } catch (DateTimeParseException dtpe) {
                                                LOGGER.log(Level.WARNING, "Could not parse date value '" + val + "' for column " + currentColumn.getName() + ". Expected format: dd-MM-yyyy. Setting to null.", dtpe);
                                                stmt.setNull(i + 1, Types.DATE);
                                            }
                                        }
                                    } else {
                                        stmt.setNull(i + 1, Types.DATE);
                                    }
                                    break;
                                case "boolean":
                                    if (!val.isEmpty()) {
                                        stmt.setBoolean(i + 1, Boolean.parseBoolean(val));
                                    } else {
                                        stmt.setNull(i + 1, Types.BOOLEAN);
                                    }
                                    break;
                                default: // varchar or other types
                                    stmt.setString(i + 1, val);
                                    break;
                            }
                        } catch (NumberFormatException | SQLException e) {
                            LOGGER.log(Level.WARNING, "Could not convert value '" + val + "' to type " + currentColumn.getType() + " for column " + currentColumn.getName() + ". Setting to null.", e);

                        }
                        hashBuilder.append(val).append("|"); //While looping, it also combines all values with a | separator to build a row_hash column.
                    }
                    stmt.setString(columns.size() + 1, computeHash(hashBuilder.toString()));
                    //add batch of statements. It's not batch of data
                    stmt.addBatch(); // Adds a set of parameters (cell values/data and row_hash) to this PreparedStatement object's batch of statements.
                }
                stmt.executeBatch(); //Java dynamically creates SQL statements, PostgreSQL comparesa and executes the statements.
            }
        }
    }

    //MD5 hash function to compute MD5 hash for each row of the combined values of all columns
    private static String computeHash(String input) {
        try {
            MessageDigest md = MessageDigest.getInstance("MD5");
            byte[] digest = md.digest(input.getBytes());
            StringBuilder sb = new StringBuilder();
            for (byte b : digest) {
                sb.append(String.format("%02x", b));
            }
            return sb.toString();
        } catch (Exception e) {
            throw new RuntimeException("Error computing hash", e);
        }
    }

    //Insert from Staging Table into Final Table
    //Delta = difference = changes = updates
    //"statement" = "clause"
    //%s - alias for staging
    public static int applyDelta(String stagingTable, String finalTable, List<ColumnDefinition> columns) throws SQLException {
        String lowerStagingTable = stagingTable.toLowerCase();
        String lowerFinalTable = finalTable.toLowerCase();
        try (Connection conn = getConnection(); Statement stmt = conn.createStatement()) {
            //Builds key statement that is used to determine which columns are marked as isKey = true in the ColumnDefinition list to match staging rows to final table rows.
            String keyClause = String.join(" AND ", columns.stream().filter(c -> c.isKey())
                    .map(c -> String.format("\"%s\".\"%s\" = s.\"%s\"", lowerFinalTable, c.getName().toLowerCase(), c.getName().toLowerCase()))
                    .collect(Collectors.toList()));
            //stream goes through items in a list, filter picks columns that match isKey, map changes items in a list into text,
            //collect gathers them into a list, join connects them in one string (comma or AND), and format builds the final SQL string.
            //Store all column names into a comma-separated list for the INSERT INTO statement.
            String colNames = String.join(", ", columns.stream().map(c -> "\"".concat(c.getName().toLowerCase()).concat("\"")).collect(Collectors.toList()));
            //Deletes rows from final table that are missing in staging.
            String deleteSQL = String.format("DELETE FROM \"%s\" WHERE NOT EXISTS (SELECT 1 FROM \"%s\" s WHERE %s)", lowerFinalTable, lowerStagingTable, keyClause);

            String updateSetClause = String.join(", ", columns.stream().filter(c -> !c.isKey())
                    .map(c -> String.format("\"%s\" = s.\"%s\"", c.getName().toLowerCase(), c.getName().toLowerCase()))
                    .collect(Collectors.toList()));
            if (!updateSetClause.isEmpty()) {
                updateSetClause += ", ";
            }
            //Updates rows in final table where the data has changed (row hash is different)
            String updateSQL = String.format(
                    //compare the staging table with the final table by row_hash
                    "UPDATE \"%s\" SET %srow_hash = s.row_hash, last_updated = CURRENT_TIMESTAMP FROM \"%s\" s WHERE %s AND \"%s\".row_hash <> s.row_hash",
                    lowerFinalTable,
                    updateSetClause,
                    lowerStagingTable,
                    keyClause,
                    lowerFinalTable
            );
            String insertColumnNames = colNames; //List of columns stored for inserting into the final table
            //prepares list of columns that will be used in SELECT statement to select columns from the staging table when inserting new rows into the final table.
            String insertSelectColumns = columns.stream().map(c -> "s.\"" + c.getName().toLowerCase() + "\"").collect(Collectors.joining(", "));
            //Builds INSERT INTO SQL statement for new rows to insert those new rows that exist in staging but not in final.
            String insertSQL = String.format(
                    "INSERT INTO \"%s\" (%s, row_hash) SELECT %s, s.row_hash FROM \"%s\" s LEFT JOIN \"%s\" ON %s WHERE \"%s\".%s IS NULL",
                    lowerFinalTable, insertColumnNames, insertSelectColumns, lowerStagingTable, lowerFinalTable, keyClause,
                    lowerFinalTable, columns.stream().filter(c -> c.isKey()).findFirst().map(c -> c.getName().toLowerCase()).orElse("id") // Assuming at least one key column
            );
            LOGGER.info("Executing DELETE: " + deleteSQL);
            int deletedRows = stmt.executeUpdate(deleteSQL);
            LOGGER.info("Deleted " + deletedRows + " rows from " + lowerFinalTable);
            stmt.executeUpdate(deleteSQL);
            LOGGER.info("Executing UPDATE: " + updateSQL);
            int updatedRows = stmt.executeUpdate(updateSQL);
            LOGGER.info("Updated " + updatedRows + " rows in " + lowerFinalTable);
            LOGGER.info("Executing INSERT: " + insertSQL);
            int insertedRows = stmt.executeUpdate(insertSQL);
            LOGGER.info("Inserted " + insertedRows + " rows into " + lowerFinalTable);
            //total processed rows = deleted rows + updated rows + inserted rows
            var totalProcessedRows = deletedRows + updatedRows + insertedRows;
            LOGGER.info("Total Processed Rows: " + totalProcessedRows);
            return totalProcessedRows;
        }
    }
}
