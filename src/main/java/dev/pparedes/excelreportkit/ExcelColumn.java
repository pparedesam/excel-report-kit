package dev.pparedes.excelreportkit;

import java.lang.annotation.Documented;
import java.lang.annotation.ElementType;
import java.lang.annotation.Retention;
import java.lang.annotation.RetentionPolicy;
import java.lang.annotation.Target;

/**
 * Maps a record component or field to an Excel column. Unannotated members are ignored.
 *
 * <p>Supported types: {@code String}, {@code int/Integer}, {@code long/Long}, {@code double/Double},
 * {@code BigDecimal}, {@code boolean/Boolean}, {@code LocalDate}, {@code LocalDateTime} and enums.
 */
@Documented
@Retention(RetentionPolicy.RUNTIME)
@Target({ElementType.FIELD, ElementType.RECORD_COMPONENT})
public @interface ExcelColumn {

    /** Header text; defaults to the member name. Also used to locate the column on import (case-insensitive). */
    String header() default "";

    /** Column position, ascending. Ties keep declaration order. */
    int order() default Integer.MAX_VALUE;

    /**
     * Excel number/date format, e.g. {@code "#,##0.00"} or {@code "dd/mm/yyyy"}. Empty means a sensible
     * default per type ({@code #,##0.00} for decimals, {@code yyyy-mm-dd} for dates). For {@code BigDecimal}
     * the number of decimals in the format also sets the scale of imported values.
     */
    String format() default "";

    /** Column width in characters; {@code -1} picks a width from the header and the type. */
    int width() default -1;

    /** On import, a blank cell is reported as a validation error. */
    boolean required() default false;

    /** Sum this numeric column in a totals row appended after the data. */
    boolean total() default false;
}
