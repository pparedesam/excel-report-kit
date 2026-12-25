package dev.pparedes.excelreportkit;

import dev.pparedes.excelreportkit.Fixtures.Payment;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.math.BigDecimal;

import static dev.pparedes.excelreportkit.Fixtures.export;
import static dev.pparedes.excelreportkit.Fixtures.payments;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

class FormattingTest {

    private static final int ROWS = 20;

    private XSSFWorkbook workbook;
    private XSSFSheet sheet;

    @BeforeEach
    void exportSample() throws Exception {
        byte[] xlsx = export(ExcelExporter.forType(Payment.class), payments(ROWS));
        workbook = new XSSFWorkbook(new ByteArrayInputStream(xlsx));
        sheet = workbook.getSheet("Payments");
    }

    @AfterEach
    void close() throws Exception {
        workbook.close();
    }

    @Test
    void headersFollowOrderAndAreStyled() {
        String[] expected = {"ID", "Customer", "Amount", "Due date", "Status", "Paid", "Created at", "Rate"};
        for (int i = 0; i < expected.length; i++) {
            XSSFCell cell = sheet.getRow(0).getCell(i);
            assertEquals(expected[i], cell.getStringCellValue());
            assertTrue(cell.getCellStyle().getFont().getBold());
            assertEquals(FillPatternType.SOLID_FOREGROUND, cell.getCellStyle().getFillPattern());
            assertEquals(IndexedColors.GREY_25_PERCENT.getIndex(), cell.getCellStyle().getFillForegroundColor());
        }
        assertEquals(8, sheet.getRow(0).getLastCellNum()); // unannotated component is not exported
    }

    @Test
    void appliesDeclaredAndDefaultFormats() {
        var row = sheet.getRow(1);
        assertEquals("0", row.getCell(0).getCellStyle().getDataFormatString());
        assertEquals("#,##0.00", row.getCell(2).getCellStyle().getDataFormatString());
        assertEquals("dd/mm/yyyy", row.getCell(3).getCellStyle().getDataFormatString());
        assertEquals("yyyy-mm-dd hh:mm:ss", row.getCell(6).getCellStyle().getDataFormatString());
        assertEquals("0.0000", row.getCell(7).getCellStyle().getDataFormatString());
    }

    @Test
    void writesNativeCellTypes() {
        var row = sheet.getRow(1);
        assertEquals(CellType.NUMERIC, row.getCell(0).getCellType());
        assertEquals(12.84, row.getCell(2).getNumericCellValue(), 1e-9);
        assertTrue(org.apache.poi.ss.usermodel.DateUtil.isCellDateFormatted(row.getCell(3)));
        assertEquals("PAID", row.getCell(4).getStringCellValue());
        assertEquals(CellType.BOOLEAN, row.getCell(5).getCellType());
    }

    @Test
    void appliesColumnWidths() {
        assertEquals(30 * 256, sheet.getColumnWidth(1)); // explicit width
        assertEquals(12 * 256, sheet.getColumnWidth(0)); // INTEGER default
        assertEquals(14 * 256, sheet.getColumnWidth(2)); // DECIMAL default beats "Amount" + padding
    }

    @Test
    void freezesHeaderAndAddsAutoFilter() {
        assertEquals(1, sheet.getPaneInformation().getHorizontalSplitPosition());
        assertTrue(sheet.getPaneInformation().isFreezePane());
        assertEquals("A1:H" + (ROWS + 1), sheet.getCTWorksheet().getAutoFilter().getRef());
    }

    @Test
    void appendsTotalsRowWithFormulaAndCachedValue() {
        var totals = sheet.getRow(ROWS + 1);
        assertEquals("TOTAL", totals.getCell(0).getStringCellValue());
        XSSFCell sum = totals.getCell(2);
        assertEquals("SUM(C2:C21)", sum.getCellFormula());
        BigDecimal expected = payments(ROWS).stream().map(Payment::amount).reduce(BigDecimal.ZERO, BigDecimal::add);
        assertEquals(expected.doubleValue(), sum.getNumericCellValue(), 1e-9);
        assertEquals("#,##0.00", sum.getCellStyle().getDataFormatString());
        assertTrue(sum.getCellStyle().getFont().getBold());
    }

    @Test
    void reusesOneStylePerColumn() {
        // header + totals label + (data + totals) per column + the default style
        assertTrue(workbook.getNumCellStyles() <= 2 + 2 * 8 + 1, "styles: " + workbook.getNumCellStyles());
    }
}
