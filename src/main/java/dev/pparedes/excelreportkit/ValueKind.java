package dev.pparedes.excelreportkit;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;

/** How a Java type is stored in a cell. */
enum ValueKind {

    TEXT(null, 20),
    INTEGER("0", 12),
    DECIMAL("#,##0.00", 14),
    BOOLEAN(null, 8),
    DATE("yyyy-mm-dd", 12),
    DATE_TIME("yyyy-mm-dd hh:mm:ss", 20),
    ENUM(null, 14);

    final String defaultFormat;
    final int defaultWidth;

    ValueKind(String defaultFormat, int defaultWidth) {
        this.defaultFormat = defaultFormat;
        this.defaultWidth = defaultWidth;
    }

    boolean isNumeric() {
        return this == INTEGER || this == DECIMAL;
    }

    static ValueKind of(Class<?> type) {
        if (type == String.class) {
            return TEXT;
        }
        if (type == int.class || type == Integer.class || type == long.class || type == Long.class) {
            return INTEGER;
        }
        if (type == double.class || type == Double.class || type == BigDecimal.class) {
            return DECIMAL;
        }
        if (type == boolean.class || type == Boolean.class) {
            return BOOLEAN;
        }
        if (type == LocalDate.class) {
            return DATE;
        }
        if (type == LocalDateTime.class) {
            return DATE_TIME;
        }
        if (type.isEnum()) {
            return ENUM;
        }
        return null;
    }
}
