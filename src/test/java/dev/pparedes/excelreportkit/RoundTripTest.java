package dev.pparedes.excelreportkit;

import dev.pparedes.excelreportkit.Fixtures.Customer;
import dev.pparedes.excelreportkit.Fixtures.Payment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.math.BigDecimal;
import java.util.List;

import static dev.pparedes.excelreportkit.Fixtures.export;
import static dev.pparedes.excelreportkit.Fixtures.payments;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

class RoundTripTest {

    @Test
    void recordsSurviveExportAndImport() {
        List<Payment> original = payments(250);

        byte[] xlsx = export(ExcelExporter.forType(Payment.class), original);
        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));

        assertFalse(result.hasErrors(), () -> result.errors().toString());
        assertEquals(original, result.rows()); // record equality: BigDecimal scale, nulls, enums, dates
    }

    @Test
    void pojosSurviveExportAndImport() {
        List<Customer> original = List.of(
                new Customer("C-001", "Ana Quispe", new BigDecimal("15000.00"), 3),
                new Customer("C-002", "Luis Ramos", null, null),
                new Customer("00123", "Rosa Huamán", new BigDecimal("0.10"), 0));

        byte[] xlsx = export(ExcelExporter.forType(Customer.class), original);
        List<Customer> imported = ExcelImporter.forType(Customer.class).read(new ByteArrayInputStream(xlsx)).rows();

        assertEquals(3, imported.size());
        for (int i = 0; i < original.size(); i++) {
            assertEquals(original.get(i).code(), imported.get(i).code());
            assertEquals(original.get(i).name(), imported.get(i).name());
            assertEquals(original.get(i).creditLine(), imported.get(i).creditLine());
            assertEquals(original.get(i).accounts(), imported.get(i).accounts());
        }
    }

    @Test
    void rollsOverToNewSheetsAndReadsThemAllBack() throws Exception {
        List<Payment> original = payments(10);
        // 5 rows per sheet = header + 3 data rows + totals row
        byte[] xlsx = export(ExcelExporter.forType(Payment.class).maxRowsPerSheet(5), original);

        try (Workbook wb = new XSSFWorkbook(new ByteArrayInputStream(xlsx))) {
            assertEquals(4, wb.getNumberOfSheets());
            assertEquals("Payments", wb.getSheetName(0));
            assertEquals("Payments (4)", wb.getSheetName(3));
            assertEquals(4, wb.getSheetAt(0).getLastRowNum()); // header, 3 rows, totals
        }
        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));
        assertEquals(original, result.rows());
    }

    @Test
    void emptyExportHasHeaderOnly() throws Exception {
        byte[] xlsx = export(ExcelExporter.forType(Payment.class), List.of());

        try (Workbook wb = new XSSFWorkbook(new ByteArrayInputStream(xlsx))) {
            assertEquals("ID", wb.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
            // totals row right after the header, summing nothing
            assertEquals("TOTAL", wb.getSheetAt(0).getRow(1).getCell(0).getStringCellValue());
            assertEquals(0d, wb.getSheetAt(0).getRow(1).getCell(2).getNumericCellValue());
        }
        ImportResult<Payment> result = ExcelImporter.forType(Payment.class).read(new ByteArrayInputStream(xlsx));
        assertTrue(result.rows().isEmpty());
        assertFalse(result.hasErrors());
    }
}
