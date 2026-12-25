package dev.pparedes.excelreportkit;

import java.lang.invoke.MethodHandle;

/** Resolved metadata for one column. Immutable. */
record ColumnMapping(
        String name,
        Class<?> type,
        ValueKind kind,
        String header,
        int order,
        String format,
        int width,
        boolean required,
        boolean total,
        Integer decimalScale,
        MethodHandle getter) {

    Object read(Object target) {
        try {
            return getter.invoke(target);
        } catch (Throwable e) {
            throw new ExcelReportException("Cannot read '" + name + "' from " + target.getClass().getName(), e);
        }
    }

    /** Width in characters to apply to the sheet column. */
    int effectiveWidth() {
        if (width > 0) {
            return Math.min(width, 255);
        }
        return Math.min(Math.max(header.length() + 4, kind.defaultWidth), 255);
    }

    /** Number of decimals declared by a format such as {@code #,##0.00}; {@code null} for non-numeric formats. */
    static Integer scaleOf(String format) {
        if (format == null || format.isEmpty()) {
            return null;
        }
        String section = format.split(";", -1)[0];
        int dot = section.indexOf('.');
        if (dot < 0) {
            return section.matches(".*[0#].*") ? 0 : null;
        }
        int scale = 0;
        for (int i = dot + 1; i < section.length() && (section.charAt(i) == '0' || section.charAt(i) == '#'); i++) {
            scale++;
        }
        return scale;
    }
}
