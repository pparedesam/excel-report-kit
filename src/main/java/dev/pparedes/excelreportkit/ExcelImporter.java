package dev.pparedes.excelreportkit;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeParseException;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.regex.Pattern;

/**
 * Reads an {@code .xlsx}/{@code .xls} file back into annotated records or POJOs.
 *
 * <pre>{@code
 * ImportResult<Payment> result = ExcelImporter.forType(Payment.class)
 *         .validator((p, errors) -> { if (p.amount().signum() <= 0) errors.reject("Amount", "must be positive"); })
 *         .read(upload.getInputStream());
 * if (result.hasErrors()) {
 *     return badRequest(result.errors());   // every problem, with row and column
 * }
 * }</pre>
 *
 * Columns are matched by header text (case-insensitive, any order); unknown columns are ignored. A row with
 * problems is reported and skipped instead of aborting the import. Sheets named like the exporter's rollover
 * ("Name", "Name (2)"...) are all read; otherwise the first sheet is used. Immutable and thread-safe.
 */
public final class ExcelImporter<T> {

    private final SheetMapping<T> mapping;
    private final RowValidator<? super T> validator;

    private ExcelImporter(SheetMapping<T> mapping, RowValidator<? super T> validator) {
        this.mapping = mapping;
        this.validator = validator;
    }

    public static <T> ExcelImporter<T> forType(Class<T> type) {
        return new ExcelImporter<>(SheetMapping.of(type), null);
    }

    /** Business rules applied to each converted row; violations are collected like conversion errors. */
    public ExcelImporter<T> validator(RowValidator<? super T> rowValidator) {
        return new ExcelImporter<>(mapping, Objects.requireNonNull(rowValidator, "validator must not be null"));
    }

    /**
     * Reads the workbook. The stream is consumed but not closed.
     *
     * @throws ExcelReportException if the stream is not a readable Excel file
     */
    public ImportResult<T> read(InputStream in) {
        Objects.requireNonNull(in, "in must not be null");
        try (Workbook workbook = WorkbookFactory.create(in)) {
            List<T> rows = new ArrayList<>();
            List<RowError> errors = new ArrayList<>();
            for (Sheet sheet : sheetsToRead(workbook)) {
                readSheet(sheet, rows, errors);
            }
            return new ImportResult<>(rows, errors);
        } catch (IOException | RuntimeException e) {
            if (e instanceof ExcelReportException ere) {
                throw ere;
            }
            throw new ExcelReportException("Cannot read Excel file: " + e.getMessage(), e);
        }
    }

    private List<Sheet> sheetsToRead(Workbook workbook) {
        Pattern rollover = Pattern.compile(Pattern.quote(mapping.sheetName()) + "( \\(\\d+\\))?");
        List<Sheet> sheets = new ArrayList<>();
        for (Sheet sheet : workbook) {
            if (rollover.matcher(sheet.getSheetName()).matches()) {
                sheets.add(sheet);
            }
        }
        if (sheets.isEmpty() && workbook.getNumberOfSheets() > 0) {
            sheets.add(workbook.getSheetAt(0));
        }
        return sheets;
    }

    private void readSheet(Sheet sheet, List<T> rows, List<RowError> errors) {
        String sheetName = sheet.getSheetName();
        Row header = sheet.getRow(sheet.getFirstRowNum());
        if (header == null) {
            return; // empty sheet
        }
        List<ColumnMapping> columns = mapping.columns();
        Map<String, Integer> positions = headerPositions(header);
        int[] cellIndex = new int[columns.size()];
        boolean missingRequired = false;
        for (int c = 0; c < columns.size(); c++) {
            ColumnMapping column = columns.get(c);
            cellIndex[c] = positions.getOrDefault(SheetMapping.normalizeHeader(column.header()), -1);
            if (cellIndex[c] < 0 && column.required()) {
                errors.add(new RowError(sheetName, header.getRowNum() + 1, column.header(), "Required column is missing"));
                missingRequired = true;
            }
        }
        if (missingRequired) {
            return;
        }
        for (int r = header.getRowNum() + 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null || isBlank(row) || isTotalsRow(row, cellIndex)) {
                continue;
            }
            readRow(sheetName, row, cellIndex, rows, errors);
        }
    }

    private void readRow(String sheetName, Row row, int[] cellIndex, List<T> rows, List<RowError> errors) {
        int excelRow = row.getRowNum() + 1;
        List<ColumnMapping> columns = mapping.columns();
        Object[] values = new Object[columns.size()];
        int errorsBefore = errors.size();
        for (int c = 0; c < columns.size(); c++) {
            ColumnMapping column = columns.get(c);
            Cell cell = cellIndex[c] < 0 ? null : row.getCell(cellIndex[c]);
            try {
                values[c] = convert(cell, column);
                if (values[c] == null && column.required()) {
                    errors.add(new RowError(sheetName, excelRow, column.header(), "Value is required"));
                }
            } catch (ConversionException e) {
                errors.add(new RowError(sheetName, excelRow, column.header(), e.getMessage()));
            }
        }
        if (errors.size() > errorsBefore) {
            return;
        }
        T item;
        try {
            item = mapping.instantiate(values);
        } catch (ExcelReportException e) {
            throw e;
        } catch (RuntimeException e) {
            errors.add(new RowError(sheetName, excelRow, null, e.getMessage()));
            return;
        }
        if (validator != null) {
            validator.validate(item, (column, message) -> errors.add(new RowError(sheetName, excelRow, column, message)));
            if (errors.size() > errorsBefore) {
                return;
            }
        }
        rows.add(item);
    }

    private static Map<String, Integer> headerPositions(Row header) {
        Map<String, Integer> positions = new HashMap<>();
        for (Cell cell : header) {
            if (cell.getCellType() == CellType.STRING) {
                positions.putIfAbsent(SheetMapping.normalizeHeader(cell.getStringCellValue()), cell.getColumnIndex());
            }
        }
        return positions;
    }

    private static boolean isBlank(Row row) {
        for (Cell cell : row) {
            CellType type = cell.getCellType();
            if (type != CellType.BLANK && !(type == CellType.STRING && cell.getStringCellValue().isBlank())) {
                return false;
            }
        }
        return true;
    }

    private boolean isTotalsRow(Row row, int[] cellIndex) {
        if (!mapping.hasTotals() || cellIndex[0] < 0) {
            return false;
        }
        Cell first = row.getCell(cellIndex[0]);
        return first != null && first.getCellType() == CellType.STRING
                && first.getStringCellValue().trim().equalsIgnoreCase(mapping.totalsLabel());
    }

    // ---------------------------------------------------------------- conversion

    /** DataFormatter caches formats internally and is not thread-safe. */
    private static final ThreadLocal<DataFormatter> FORMATTER = ThreadLocal.withInitial(() -> new DataFormatter(Locale.ROOT));

    private static Object convert(Cell cell, ColumnMapping column) {
        if (cell == null) {
            return blank(column);
        }
        CellType type = cell.getCellType() == CellType.FORMULA ? cell.getCachedFormulaResultType() : cell.getCellType();
        if (type == CellType.BLANK || (type == CellType.STRING && cell.getStringCellValue().isBlank())) {
            return blank(column);
        }
        if (type == CellType.ERROR) {
            throw new ConversionException("Cell contains an Excel error");
        }
        return switch (column.kind()) {
            case TEXT -> type == CellType.STRING ? cell.getStringCellValue() : FORMATTER.get().formatCellValue(cell);
            case INTEGER -> toInteger(cell, type, column.type());
            case DECIMAL -> toDecimal(cell, type, column);
            case BOOLEAN -> toBoolean(cell, type);
            case DATE -> toDateTime(cell, type, false).toLocalDate();
            case DATE_TIME -> toDateTime(cell, type, true);
            case ENUM -> toEnum(cell, type, column.type());
        };
    }

    private static Object blank(ColumnMapping column) {
        return column.required() ? null : SheetMapping.defaultValue(column.type());
    }

    private static Object toInteger(Cell cell, CellType type, Class<?> target) {
        long value;
        if (type == CellType.NUMERIC) {
            double d = cell.getNumericCellValue();
            if (d != Math.rint(d) || Double.isInfinite(d)) {
                throw new ConversionException("Expected a whole number but found " + BigDecimal.valueOf(d).toPlainString());
            }
            value = (long) d;
        } else if (type == CellType.STRING) {
            String text = cell.getStringCellValue().trim();
            try {
                value = Long.parseLong(text);
            } catch (NumberFormatException e) {
                throw new ConversionException("Expected a whole number but found '" + text + "'");
            }
        } else {
            throw new ConversionException("Expected a whole number but found " + describe(type));
        }
        if (target == int.class || target == Integer.class) {
            if (value < Integer.MIN_VALUE || value > Integer.MAX_VALUE) {
                throw new ConversionException("Number " + value + " is out of range");
            }
            return (int) value;
        }
        return value;
    }

    private static Object toDecimal(Cell cell, CellType type, ColumnMapping column) {
        BigDecimal value;
        if (type == CellType.NUMERIC) {
            value = BigDecimal.valueOf(cell.getNumericCellValue());
        } else if (type == CellType.STRING) {
            String text = cell.getStringCellValue().trim();
            try {
                value = new BigDecimal(text);
            } catch (NumberFormatException e) {
                throw new ConversionException("Expected a number but found '" + text + "'");
            }
        } else {
            throw new ConversionException("Expected a number but found " + describe(type));
        }
        if (column.type() == BigDecimal.class) {
            return column.decimalScale() == null ? value : value.setScale(column.decimalScale(), RoundingMode.HALF_UP);
        }
        return value.doubleValue();
    }

    private static Boolean toBoolean(Cell cell, CellType type) {
        if (type == CellType.BOOLEAN) {
            return cell.getBooleanCellValue();
        }
        String text = type == CellType.STRING ? cell.getStringCellValue().trim().toLowerCase(Locale.ROOT)
                : FORMATTER.get().formatCellValue(cell);
        return switch (text) {
            case "true", "yes", "y", "1", "si", "sí" -> true;
            case "false", "no", "n", "0" -> false;
            default -> throw new ConversionException("Expected true/false but found '" + text + "'");
        };
    }

    private static LocalDateTime toDateTime(Cell cell, CellType type, boolean withTime) {
        if (type == CellType.NUMERIC) {
            double d = cell.getNumericCellValue();
            if (!DateUtil.isValidExcelDate(d)) {
                throw new ConversionException("Expected a date but found " + d);
            }
            return DateUtil.getLocalDateTime(d);
        }
        if (type == CellType.STRING) {
            String text = cell.getStringCellValue().trim();
            try {
                return withTime ? LocalDateTime.parse(text.replace(' ', 'T')) : LocalDate.parse(text).atStartOfDay();
            } catch (DateTimeParseException e) {
                throw new ConversionException("Expected a " + (withTime ? "date-time (yyyy-MM-dd HH:mm:ss)" : "date (yyyy-MM-dd)")
                        + " but found '" + text + "'");
            }
        }
        throw new ConversionException("Expected a date but found " + describe(type));
    }

    @SuppressWarnings({"unchecked", "rawtypes"})
    private static Object toEnum(Cell cell, CellType type, Class<?> target) {
        String text = type == CellType.STRING ? cell.getStringCellValue().trim() : FORMATTER.get().formatCellValue(cell);
        for (Object constant : target.getEnumConstants()) {
            if (((Enum) constant).name().equalsIgnoreCase(text)) {
                return constant;
            }
        }
        throw new ConversionException("Expected one of " + Arrays.toString(target.getEnumConstants())
                + " but found '" + text + "'");
    }

    private static String describe(CellType type) {
        return type.name().toLowerCase(Locale.ROOT) + " cell";
    }

    private static final class ConversionException extends RuntimeException {
        ConversionException(String message) {
            super(message, null, false, false);
        }
    }
}
