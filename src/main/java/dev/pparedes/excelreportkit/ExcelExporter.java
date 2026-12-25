package dev.pparedes.excelreportkit;

import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

import java.io.IOException;
import java.io.OutputStream;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.Iterator;
import java.util.List;
import java.util.Objects;
import java.util.stream.Stream;

/**
 * Streams annotated records or POJOs into an {@code .xlsx} file with constant memory.
 *
 * <pre>{@code
 * ExcelExporter.forType(Invoice.class).write(invoiceRepository.streamAll(), outputStream);
 * }</pre>
 *
 * Rows are flushed to a compressed temp file every {@link #windowSize(int) windowSize} rows (SXSSF), so a
 * million-row export needs roughly the same heap as a hundred-row one. When a sheet reaches Excel's row
 * limit the export continues on "Name (2)", "Name (3)"... Instances are immutable and thread-safe.
 */
public final class ExcelExporter<T> {

    /** Excel's hard limit: 1,048,576 rows per sheet, header included. */
    public static final int EXCEL_MAX_ROWS = SpreadsheetVersion.EXCEL2007.getMaxRows();

    private static final int DEFAULT_WINDOW = 200;

    private final SheetMapping<T> mapping;
    private final int windowSize;
    private final int maxRowsPerSheet;

    private ExcelExporter(SheetMapping<T> mapping, int windowSize, int maxRowsPerSheet) {
        this.mapping = mapping;
        this.windowSize = windowSize;
        this.maxRowsPerSheet = maxRowsPerSheet;
    }

    /**
     * @throws ExcelReportException if the type has no {@code @ExcelColumn} members or uses an unsupported type
     */
    public static <T> ExcelExporter<T> forType(Class<T> type) {
        return new ExcelExporter<>(SheetMapping.of(type), DEFAULT_WINDOW, EXCEL_MAX_ROWS);
    }

    /** Rows kept in memory before flushing to disk (default 200). */
    public ExcelExporter<T> windowSize(int rows) {
        if (rows < 1) {
            throw new IllegalArgumentException("windowSize must be positive");
        }
        return new ExcelExporter<>(mapping, rows, maxRowsPerSheet);
    }

    /** Total rows per sheet, header and totals included, before rolling over to a new sheet. */
    public ExcelExporter<T> maxRowsPerSheet(int rows) {
        int minimum = mapping.hasTotals() ? 3 : 2;
        if (rows < minimum || rows > EXCEL_MAX_ROWS) {
            throw new IllegalArgumentException("maxRowsPerSheet must be between " + minimum + " and " + EXCEL_MAX_ROWS);
        }
        return new ExcelExporter<>(mapping, windowSize, rows);
    }

    /** Writes all rows; returns the number of data rows written. The stream is consumed but not closed. */
    public long write(Stream<? extends T> rows, OutputStream out) {
        Objects.requireNonNull(rows, "rows must not be null");
        return write(rows.iterator(), out);
    }

    /** Writes all rows; returns the number of data rows written. */
    public long write(Iterable<? extends T> rows, OutputStream out) {
        Objects.requireNonNull(rows, "rows must not be null");
        return write(rows.iterator(), out);
    }

    /**
     * Writes all rows; returns the number of data rows written. {@code out} is flushed but not closed.
     *
     * @throws ExcelReportException if writing fails
     */
    public long write(Iterator<? extends T> rows, OutputStream out) {
        Objects.requireNonNull(rows, "rows must not be null");
        Objects.requireNonNull(out, "out must not be null");
        SXSSFWorkbook workbook = new SXSSFWorkbook(null, windowSize, true, false);
        try {
            Styles styles = new Styles(workbook, mapping.columns());
            SheetWriter writer = null;
            int sheetNumber = 0;
            long written = 0;
            int dataRowsPerSheet = maxRowsPerSheet - 1 - (mapping.hasTotals() ? 1 : 0);
            while (rows.hasNext()) {
                T item = rows.next();
                if (item == null) {
                    continue;
                }
                if (writer == null || writer.dataRows == dataRowsPerSheet) {
                    if (writer != null) {
                        writer.finish();
                    }
                    writer = new SheetWriter(workbook, styles, ++sheetNumber);
                }
                writer.append(item);
                written++;
            }
            if (writer == null) {
                writer = new SheetWriter(workbook, styles, 1);
            }
            writer.finish();
            workbook.write(out);
            out.flush();
            return written;
        } catch (IOException e) {
            throw new ExcelReportException("Cannot write Excel file", e);
        } finally {
            workbook.dispose();
            try {
                workbook.close();
            } catch (IOException ignored) {
                // temp files are already deleted by dispose()
            }
        }
    }

    private String sheetName(int number) {
        String base = mapping.sheetName();
        if (number == 1) {
            return base;
        }
        String suffix = " (" + number + ")";
        int maxBase = 31 - suffix.length();
        return (base.length() > maxBase ? base.substring(0, maxBase) : base) + suffix;
    }

    /** One cell style per column, created once: Excel caps a workbook at 64,000 styles. */
    private static final class Styles {
        final CellStyle header;
        final CellStyle[] data;
        final CellStyle[] totals;
        final CellStyle totalsLabel;

        Styles(SXSSFWorkbook workbook, List<ColumnMapping> columns) {
            DataFormat formats = workbook.createDataFormat();
            Font bold = workbook.createFont();
            bold.setBold(true);

            header = workbook.createCellStyle();
            header.setFont(bold);
            header.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            header.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            header.setBorderBottom(BorderStyle.THIN);
            header.setAlignment(HorizontalAlignment.CENTER);

            totalsLabel = workbook.createCellStyle();
            totalsLabel.setFont(bold);
            totalsLabel.setBorderTop(BorderStyle.THIN);

            data = new CellStyle[columns.size()];
            totals = new CellStyle[columns.size()];
            for (int i = 0; i < columns.size(); i++) {
                ColumnMapping column = columns.get(i);
                data[i] = workbook.createCellStyle();
                if (column.format() != null) {
                    data[i].setDataFormat(formats.getFormat(column.format()));
                }
                totals[i] = workbook.createCellStyle();
                totals[i].cloneStyleFrom(data[i]);
                totals[i].setFont(bold);
                totals[i].setBorderTop(BorderStyle.THIN);
            }
        }
    }

    private final class SheetWriter {
        private final SXSSFSheet sheet;
        private final Styles styles;
        private final List<ColumnMapping> columns = mapping.columns();
        private final BigDecimal[] sums;
        private int dataRows;

        SheetWriter(SXSSFWorkbook workbook, Styles styles, int number) {
            this.sheet = workbook.createSheet(sheetName(number));
            this.styles = styles;
            this.sums = new BigDecimal[columns.size()];
            Row header = sheet.createRow(0);
            for (int i = 0; i < columns.size(); i++) {
                ColumnMapping column = columns.get(i);
                sheet.setColumnWidth(i, column.effectiveWidth() * 256);
                Cell cell = header.createCell(i);
                cell.setCellValue(column.header());
                cell.setCellStyle(styles.header);
                sums[i] = BigDecimal.ZERO;
            }
            if (mapping.freezeHeader()) {
                sheet.createFreezePane(0, 1);
            }
        }

        void append(T item) {
            Row row = sheet.createRow(++dataRows);
            for (int i = 0; i < columns.size(); i++) {
                ColumnMapping column = columns.get(i);
                Object value = column.read(item);
                if (value == null) {
                    continue;
                }
                Cell cell = row.createCell(i);
                cell.setCellStyle(styles.data[i]);
                setValue(cell, column.kind(), value);
                if (column.total()) {
                    sums[i] = sums[i].add(toBigDecimal(value));
                }
            }
        }

        void finish() {
            int lastDataRow = dataRows; // 0-based index of the last data row
            if (mapping.autoFilter()) {
                sheet.setAutoFilter(new CellRangeAddress(0, Math.max(lastDataRow, 1), 0, columns.size() - 1));
            }
            if (!mapping.hasTotals()) {
                return;
            }
            Row row = sheet.createRow(lastDataRow + 1);
            for (int i = 0; i < columns.size(); i++) {
                ColumnMapping column = columns.get(i);
                if (column.total()) {
                    Cell cell = row.createCell(i);
                    cell.setCellStyle(styles.totals[i]);
                    if (dataRows > 0) {
                        String letter = CellReference.convertNumToColString(i);
                        cell.setCellFormula("SUM(" + letter + "2:" + letter + (lastDataRow + 1) + ")");
                    }
                    cell.setCellValue(sums[i].doubleValue()); // cached result for readers that do not recalculate
                } else if (i == 0) {
                    Cell cell = row.createCell(0);
                    cell.setCellValue(mapping.totalsLabel());
                    cell.setCellStyle(styles.totalsLabel);
                }
            }
        }
    }

    private static void setValue(Cell cell, ValueKind kind, Object value) {
        switch (kind) {
            case TEXT -> cell.setCellValue((String) value);
            case INTEGER, DECIMAL -> cell.setCellValue(((Number) value).doubleValue());
            case BOOLEAN -> cell.setCellValue((Boolean) value);
            case DATE -> cell.setCellValue((LocalDate) value);
            case DATE_TIME -> cell.setCellValue((LocalDateTime) value);
            case ENUM -> cell.setCellValue(((Enum<?>) value).name());
        }
    }

    private static BigDecimal toBigDecimal(Object value) {
        if (value instanceof BigDecimal bd) {
            return bd;
        }
        if (value instanceof Double || value instanceof Float) {
            return BigDecimal.valueOf(((Number) value).doubleValue());
        }
        return BigDecimal.valueOf(((Number) value).longValue());
    }
}
