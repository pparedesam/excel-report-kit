package dev.pparedes.excelreportkit;

import org.junit.jupiter.api.Test;

import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

class MappingTest {

    record NoColumns(String name) {
    }

    record Unsupported(@ExcelColumn Map<String, String> attributes) {
    }

    record TotalOnText(@ExcelColumn(total = true) String name) {
    }

    record DuplicateHeader(@ExcelColumn(header = "Name") String first, @ExcelColumn(header = " name ") String second) {
    }

    @ExcelSheet(name = "Branch offices / Lima: [2026]")
    record UnsafeName(@ExcelColumn String code) {
    }

    record Defaults(@ExcelColumn(order = 2) String second, @ExcelColumn(order = 1) int first) {
    }

    @Test
    void rejectsInvalidMappingsEarly() {
        assertTrue(assertThrows(ExcelReportException.class, () -> ExcelExporter.forType(NoColumns.class))
                .getMessage().contains("no @ExcelColumn"));
        assertTrue(assertThrows(ExcelReportException.class, () -> ExcelExporter.forType(Unsupported.class))
                .getMessage().contains("Unsupported type java.util.Map"));
        assertTrue(assertThrows(ExcelReportException.class, () -> ExcelImporter.forType(TotalOnText.class))
                .getMessage().contains("requires a numeric type"));
        assertTrue(assertThrows(ExcelReportException.class, () -> ExcelExporter.forType(DuplicateHeader.class))
                .getMessage().contains("Duplicate header"));
    }

    @Test
    void sanitizesSheetNames() {
        String name = SheetMapping.of(UnsafeName.class).sheetName();
        assertTrue(name.length() <= 31);
        assertTrue(name.chars().noneMatch(ch -> "/\\?*[]:".indexOf(ch) >= 0), name);
    }

    @Test
    void appliesDefaultsAndOrder() {
        SheetMapping<Defaults> mapping = SheetMapping.of(Defaults.class);
        assertEquals("Defaults", mapping.sheetName());
        assertEquals(List.of("first", "second"), mapping.columns().stream().map(ColumnMapping::header).toList());
        assertTrue(mapping.freezeHeader() && mapping.autoFilter());
    }

    @Test
    void derivesDecimalScaleFromFormat() {
        assertEquals(2, ColumnMapping.scaleOf("#,##0.00"));
        assertEquals(4, ColumnMapping.scaleOf("0.0000;[Red]-0.0000"));
        assertEquals(0, ColumnMapping.scaleOf("#,##0"));
        assertNull(ColumnMapping.scaleOf("@"));
        assertNull(ColumnMapping.scaleOf(""));
    }

    @Test
    void validatesExporterSettings() {
        ExcelExporter<Defaults> exporter = ExcelExporter.forType(Defaults.class);
        assertThrows(IllegalArgumentException.class, () -> exporter.windowSize(0));
        assertThrows(IllegalArgumentException.class, () -> exporter.maxRowsPerSheet(1));
        assertThrows(IllegalArgumentException.class, () -> exporter.maxRowsPerSheet(ExcelExporter.EXCEL_MAX_ROWS + 1));
    }
}
