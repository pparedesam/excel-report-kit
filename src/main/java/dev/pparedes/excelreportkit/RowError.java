package dev.pparedes.excelreportkit;

/**
 * A problem found while importing one row.
 *
 * @param sheet   sheet name
 * @param row     1-based row number as shown in Excel
 * @param column  column header, or {@code null} for row-level problems
 * @param message human-readable description, safe to show to the user who uploaded the file
 */
public record RowError(String sheet, int row, String column, String message) {

    @Override
    public String toString() {
        return sheet + "!" + row + (column == null ? "" : " [" + column + "]") + ": " + message;
    }
}
