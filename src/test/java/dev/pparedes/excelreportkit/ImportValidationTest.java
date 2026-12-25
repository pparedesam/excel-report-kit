package dev.pparedes.excelreportkit;

import dev.pparedes.excelreportkit.Fixtures.Payment;
import dev.pparedes.excelreportkit.Fixtures.Status;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

class ImportValidationTest {

    /** Builds a workbook by hand, the way a user would fill a template. Values may be String, Number or Boolean. */
    private static byte[] workbook(Object[]... rows) throws IOException {
        try (XSSFWorkbook wb = new XSSFWorkbook(); ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            Sheet sheet = wb.createSheet("Upload");
            for (int r = 0; r < rows.length; r++) {
                Row row = sheet.createRow(r);
                for (int c = 0; c < rows[r].length; c++) {
                    Object value = rows[r][c];
                    if (value instanceof String s) {
                        row.createCell(c).setCellValue(s);
                    } else if (value instanceof Number n) {
                        row.createCell(c).setCellValue(n.doubleValue());
                    } else if (value instanceof Boolean b) {
                        row.createCell(c).setCellValue(b);
                    }
                }
            }
            wb.write(out);
            return out.toByteArray();
        }
    }

    @Test
    void collectsEveryProblemWithRowAndColumnInsteadOfFailingFast() throws IOException {
        byte[] xlsx = workbook(
                new Object[]{"ID", "Customer", "Amount", "Due date", "Status", "Paid"},
                new Object[]{1, "Valid row", 10.5, "2026-02-01", "PAID", true},
                new Object[]{"abc", "Bad id", 1, null, "PAID", false},
                new Object[]{3, null, 1, null, "PENDING", false},
                new Object[]{4, "Bad amount", "12,5x", null, "PAID", false},
                new Object[]{5, "Bad status", 1, null, "CANCELLED", false},
                new Object[]{6, "Bad date", 1, "2026-13-01", "paid", "maybe"},
                new Object[]{7.5, "Fractional id", 1, null, "PAID", false},
                new Object[]{8, "Lowercase enum and text values", "99.999", "2026-03-31", "overdue", "yes"});

        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));

        assertEquals(List.of(
                new RowError("Upload", 3, "ID", "Expected a whole number but found 'abc'"),
                new RowError("Upload", 4, "Customer", "Value is required"),
                new RowError("Upload", 5, "Amount", "Expected a number but found '12,5x'"),
                new RowError("Upload", 6, "Status", "Expected one of [PENDING, PAID, OVERDUE] but found 'CANCELLED'"),
                new RowError("Upload", 7, "Due date", "Expected a date (yyyy-MM-dd) but found '2026-13-01'"),
                new RowError("Upload", 7, "Paid", "Expected true/false but found 'maybe'"),
                new RowError("Upload", 8, "ID", "Expected a whole number but found 7.5")
        ), result.errors());

        assertEquals(2, result.rows().size());
        Payment first = result.rows().get(0);
        assertEquals(new BigDecimal("10.50"), first.amount()); // scale taken from "#,##0.00"
        assertEquals(LocalDate.of(2026, 2, 1), first.dueDate());
        Payment last = result.rows().get(1);
        assertEquals(new BigDecimal("100.00"), last.amount()); // HALF_UP to the format's scale
        assertEquals(Status.OVERDUE, last.status());
        assertTrue(last.paid());
    }

    @Test
    void runsBusinessValidatorOnConvertedRows() throws IOException {
        byte[] xlsx = workbook(
                new Object[]{"ID", "Customer", "Amount"},
                new Object[]{1, "Ok", 10},
                new Object[]{2, "Negative", -5},
                new Object[]{3, "Zero", 0});

        ImportResult<Payment> result = ExcelImporter.forType(Payment.class)
                .validator((p, errors) -> {
                    if (p.amount().signum() <= 0) {
                        errors.reject("Amount", "must be greater than zero");
                    }
                    if (p.customer().equals("Zero")) {
                        errors.reject("customer is blocked");
                    }
                })
                .read(new ByteArrayInputStream(xlsx));

        assertEquals(List.of(1L), result.rows().stream().map(Payment::id).toList());
        assertEquals(List.of(
                new RowError("Upload", 3, "Amount", "must be greater than zero"),
                new RowError("Upload", 4, "Amount", "must be greater than zero"),
                new RowError("Upload", 4, null, "customer is blocked")
        ), result.errors());
    }

    @Test
    void matchesHeadersCaseInsensitivelyInAnyOrderAndIgnoresUnknownColumns() throws IOException {
        byte[] xlsx = workbook(
                new Object[]{"  customer ", "Notes", "id"},
                new Object[]{"Ana", "free text", 42},
                new Object[]{null, null, null}, // blank row is skipped
                new Object[]{"Luis", "", "43"});

        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));

        assertEquals(List.of(), result.errors());
        assertEquals(List.of("Ana", "Luis"), result.rows().stream().map(Payment::customer).toList());
        assertEquals(List.of(42L, 43L), result.rows().stream().map(Payment::id).toList());
    }

    @Test
    void reportsMissingRequiredColumnOnceInsteadOfOncePerRow() throws IOException {
        byte[] xlsx = workbook(
                new Object[]{"ID", "Amount"},
                new Object[]{1, 10},
                new Object[]{2, 20});

        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));

        assertEquals(List.of(new RowError("Upload", 1, "Customer", "Required column is missing")), result.errors());
        assertTrue(result.rows().isEmpty());
    }

    @Test
    void rejectsFilesThatAreNotExcel() {
        assertThrows(ExcelReportException.class, () -> ExcelImporter.forType(Payment.class)
                .read(new ByteArrayInputStream("id;customer\n1;Ana".getBytes())));
    }
}
